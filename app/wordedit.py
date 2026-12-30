"""Editing Word documents: text, formatting and footnotes, directly or as tracked changes.

Footnotes are always addressed by the number the reader sees (their order in the text), never by the
w:id inside footnotes.xml. All numbers and ¶ in one call refer to the document as it was before the call.
Every edit works on a copy in memory; if one fails, nothing is returned and so nothing is saved.
"""

from __future__ import annotations

import difflib
import re
from copy import deepcopy
from typing import Any, Dict, List, Optional, Tuple

import office
from office import W, XML_SPACE, EditError, _el, _mark_paragraph, _to_deleted, _wrap

REL_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
CT_NOTES = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
SPECIAL = ("separator", "continuationSeparator", "continuationNotice")
IGNORED = tuple(W + x for x in ("pPr", "bookmarkStart", "bookmarkEnd", "proofErr", "commentRangeStart",
                                "commentRangeEnd", "permStart", "permEnd"))
MARK = re.compile(r"\[\^(\d+)\]")

# child order of w:rPr in the file format
RPR_ORDER = ("rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof "
             "snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText "
             "vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange").split()
TOGGLES = {"italic": ("i", "iCs"), "bold": ("b", "bCs"), "strikethrough": ("strike",), "small_caps": ("smallCaps",)}
EMPHASIS = ("i", "b", "u", "strike", "smallCaps", "vertAlign", "highlight")
HIGHLIGHTS = ("yellow", "green", "cyan", "magenta", "blue", "red", "darkBlue", "darkCyan", "darkGreen",
              "darkMagenta", "darkRed", "darkYellow", "darkGray", "lightGray", "black")


# =========================================================================== footnote numbers

def _in(el: Any, tags: Tuple[str, ...]) -> bool:
    anc = el.getparent()
    while anc is not None:
        if anc.tag in tags:
            return True
        anc = anc.getparent()
    return False


def note_refs(doc: Any, kind: str = "footnote") -> List[Any]:
    """The reference marks Word numbers, in document order. Marks whose deletion is only tracked still count,
    as in Word, until the deletion is accepted. Marks with a custom symbol are not numbered."""
    out = []
    for el in doc.element.body.iter(W + kind + "Reference"):
        if el.get(W + "customMarkFollows") in ("1", "true", "on"):
            continue
        if _in(el, (W + "txbxContent", "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback")):
            continue
        out.append(el)
    return out


def labels(doc: Any) -> Dict[Tuple[str, str], str]:
    """(kind, w:id) -> what read_file prints between the brackets."""
    out: Dict[Tuple[str, str], str] = {}
    for kind, prefix in (("footnote", ""), ("endnote", "e")):
        for n, el in enumerate(note_refs(doc, kind), 1):
            out.setdefault((kind, el.get(W + "id")), "%s%d" % (prefix, n))
    return out


def _notes_part(doc: Any) -> Any:
    for rel in doc.part.rels.values():
        if rel.reltype.endswith("/footnotes") and not rel.is_external:
            return rel.target_part
    return None


def _notes_root(part: Any) -> Any:
    from docx.oxml.parser import parse_xml
    return parse_xml(part.blob)


def note_text(note: Any) -> str:
    if note is None:
        return "(text missing in the file)"
    return " ".join(office._para_text(p).strip() for p in note.iter(W + "p")).strip()


def notes_in_order(doc: Any) -> List[Tuple[int, Any, bool]]:
    """(visible number, w:footnote element, deletion is tracked)"""
    part = _notes_part(doc)
    by_id = {fn.get(W + "id"): fn for fn in _notes_root(part).iter(W + "footnote")
             if fn.get(W + "type") not in SPECIAL} if part is not None else {}
    return [(n, by_id.get(r.get(W + "id")), _in(r, (W + "del", W + "moveFrom"))) for n, r in enumerate(note_refs(doc), 1)]


def numbering_note(doc: Any) -> str:
    """Says so when Word itself numbers differently from 1, 2, 3 ... through the document."""
    roots = [doc.element.body]
    try:
        roots.append(doc.settings.element)
    except Exception:
        pass
    for root in roots:
        for pr in root.iter(W + "footnotePr"):
            restart, first = pr.find(W + "numRestart"), pr.find(W + "numStart")
            if (restart is not None and restart.get(W + "val") != "continuous") or \
                    (first is not None and first.get(W + "val") != "1"):
                return ("Word restarts or offsets the footnote numbers in this document. The numbers here count "
                        "through the whole document from 1.")
    return ""


# =========================================================================== *italic* and **bold**

def parse_markup(text: str) -> Tuple[str, List[str], bool]:
    """'*a* b' -> ('a b', ['i', '', ''], True). Flags per character: '', 'i', 'b' or 'bi'."""
    out: List[str] = []
    flags: List[str] = []
    on = {"i": False, "b": False}
    used = False
    i = 0
    while i < len(text):
        if text[i] == "\\" and i + 1 < len(text) and text[i + 1] == "*":
            out.append("*")
            flags.append(("b" if on["b"] else "") + ("i" if on["i"] else ""))
            i += 2
            continue
        if text[i] != "*":
            out.append(text[i])
            flags.append(("b" if on["b"] else "") + ("i" if on["i"] else ""))
            i += 1
            continue
        n = len(text[i:]) - len(text[i:].lstrip("*"))
        after = text[i + n:i + n + 1]
        kinds = {1: ("i",), 2: ("b",), 3: ("b", "i")}.get(n)
        bad = kinds is None
        if not bad:
            opening = [k for k in kinds if not on[k]]
            bad = len(opening) not in (0, len(kinds)) or \
                (bool(opening) and (not after or after.isspace())) or \
                (not opening and (not out or out[-1].isspace()))
        if bad:
            raise EditError("The * at %r can't be read as formatting. Write *italic* or **bold** without spaces inside "
                            "the asterisks, and \\* for a literal asterisk." % text[max(0, i - 15):i + n + 15])
        for k in kinds or ():
            on[k] = not on[k]
        used = True
        i += n
    if on["i"] or on["b"]:
        raise EditError("An opening * or ** has no matching end. Write \\* for a literal asterisk.")
    return "".join(out), flags, used


# =========================================================================== a paragraph as text

class Seg:
    """A piece of a paragraph: 't' text run, 'c' tab or line break, 'ref' footnote mark, 'x' something a change
    may not touch (field, link, tracked change, image)."""
    __slots__ = ("kind", "els", "text", "inner")

    def __init__(self, kind: str, els: List[Any], text: str, inner: str = ""):
        self.kind, self.els, self.text, self.inner = kind, els, text, inner


def _split_runs(p: Any) -> None:
    """One content element per run, so a text next to a tab or a page-break hint can be edited."""
    for run in p.findall(W + "r"):
        for hint in run.findall(W + "lastRenderedPageBreak"):
            run.remove(hint)
        kids = [k for k in run if k.tag != W + "rPr"]
        if not kids:
            p.remove(run)
            continue
        cur = run
        for k in kids[1:]:
            new = run.makeelement(run.tag, dict(run.attrib))
            if run.find(W + "rPr") is not None:
                new.append(deepcopy(run.find(W + "rPr")))
            new.append(k)
            cur.addnext(new)
            cur = new


class Ctx:
    def __init__(self, doc: Any, mode: str, author: str):
        self.doc, self.tracked = doc, mode == "tracked"
        self.paras = office._word_paragraphs(doc)
        self.labels = labels(doc)
        self.refs = note_refs(doc)                      # frozen: visible number n = refs[n - 1]
        self.part = _notes_part(doc)
        self.root = _notes_root(self.part) if self.part is not None else None
        self.rev = office._Rev(doc, author)
        if self.root is not None:
            ids = [int(x.get(W + "id")) for x in self.root.iter(W + "ins", W + "del", W + "rPrChange")
                   if (x.get(W + "id") or "").isdigit()]
            self.rev.next = max([self.rev.next] + [i + 1 for i in ids])
        self.styles = {s.get(W + "styleId"): s for s in doc.styles.element.iter(W + "style")}
        self.warnings: List[str] = []
        self.notes_changed = False
        self.inserted: Dict[int, Any] = {}              # edit number -> new reference mark

    # ---- reading
    def segs(self, p: Any) -> List[Seg]:
        _split_runs(p)
        out: List[Seg] = []
        depth, field = 0, None
        for ch in p:
            if not isinstance(ch.tag, str) or ch.tag in IGNORED:
                continue
            inner = office._para_text(ch, self.labels)
            if ch.tag != W + "r":
                if field is not None:
                    field.els.append(ch)
                    field.inner += inner
                else:
                    out.append(Seg("x", [ch], office.BARRIER, inner))
                continue
            kid = next(k for k in ch if k.tag != W + "rPr")
            if kid.tag == W + "fldChar" and kid.get(W + "fldCharType") == "begin":
                depth += 1
                if field is None:
                    field = Seg("x", [], office.BARRIER)
                    out.append(field)
            if field is not None:
                field.els.append(ch)
                field.inner += inner
                if kid.tag == W + "fldChar" and kid.get(W + "fldCharType") == "end":
                    depth -= 1
                    if depth <= 0:
                        depth, field = 0, None
                continue
            if kid.tag == W + "t":
                if kid.text:
                    out.append(Seg("t", [ch], kid.text))
            elif kid.tag == W + "footnoteReference" and ("footnote", kid.get(W + "id")) in self.labels:
                out.append(Seg("ref", [ch], "[^%s]" % self.labels["footnote", kid.get(W + "id")]))
            elif inner in ("\t", "\n", "\u2011"):
                out.append(Seg("c", [ch], inner))
            else:
                out.append(Seg("x", [ch], office.BARRIER, inner))
        return out

    def visible(self, p: Any) -> str:
        return "".join(s.inner if s.kind == "x" else s.text for s in self.segs(p))

    # ---- formatting as Word shows it
    def _style_value(self, sid: Optional[str], tag: str) -> Optional[Any]:
        seen = set()
        while sid and sid not in seen and sid in self.styles:
            seen.add(sid)
            st = self.styles[sid]
            rpr = st.find(W + "rPr")
            if rpr is not None and rpr.find(W + tag) is not None:
                return rpr.find(W + tag)
            based = st.find(W + "basedOn")
            sid = based.get(W + "val") if based is not None else None
        return None

    def value(self, run: Any, tag: str) -> str:
        """'' (off) or the value ('1' for switches), from the run itself, its character style or the paragraph style."""
        rpr = run.find(W + "rPr")
        el = rpr.find(W + tag) if rpr is not None else None
        if el is None:
            el = self.inherited(run, tag)
        if el is None:
            return ""
        val = el.get(W + "val")
        if val is None:
            return "single" if tag == "u" else "1"
        return "" if val in ("0", "false", "off", "none", "baseline") else ("1" if val in ("true", "on") else val)

    def inherited(self, run: Any, tag: str) -> Optional[Any]:
        rpr = run.find(W + "rPr")
        rs = rpr.find(W + "rStyle") if rpr is not None else None
        el = self._style_value(rs.get(W + "val"), tag) if rs is not None else None
        if el is None:
            p = run.getparent()
            while p is not None and p.tag != W + "p":
                p = p.getparent()
            ps = p.find(W + "pPr/" + W + "pStyle") if p is not None else None
            el = self._style_value(ps.get(W + "val"), tag) if ps is not None else None
        return el

    def emphasis(self, run: Any) -> Tuple[str, ...]:
        return tuple(self.value(run, t) for t in EMPHASIS)

    # ---- changing a run's formatting
    def set_format(self, run: Any, want: Dict[str, str]) -> bool:
        """want: tag -> '' or value. Returns False if the run already looks like that."""
        todo = {t: v for t, v in want.items() if self.value(run, t) != v}
        if not todo:
            return False
        rpr = run.find(W + "rPr")
        if rpr is None:
            rpr = _el("w:rPr")
            run.insert(0, rpr)
        before = deepcopy(rpr)
        for tag, val in todo.items():
            twins = {"i": ("i", "iCs"), "b": ("b", "bCs")}.get(tag, (tag,))
            for t in twins:
                old = rpr.find(W + t)
                if old is not None:
                    rpr.remove(old)
            styled = self.inherited(run, tag)
            for t in twins:
                if val:
                    _put_rpr(rpr, t, None if val == "1" else val)
                elif styled is not None and styled.get(W + "val") not in ("0", "false", "none", "baseline"):
                    _put_rpr(rpr, t, {"u": "none", "highlight": "none", "vertAlign": "baseline"}.get(t, "0"))
        if self.tracked and rpr.find(W + "rPrChange") is None and not _in(run, (W + "ins",)):
            for x in before.findall(W + "rPrChange"):
                before.remove(x)
            ch = self.rev.mark("w:rPrChange")
            ch.append(before)
            rpr.append(ch)
        return True


def _put_rpr(rpr: Any, tag: str, val: Optional[str]) -> None:
    el = _el("w:" + tag, **({"val": val} if val is not None else {}))
    later = {W + t for t in RPR_ORDER[RPR_ORDER.index(tag) + 1:]}
    for k in rpr:
        if k.tag in later:
            k.addprevious(el)
            return
    rpr.append(el)


def _new_runs(base: Optional[Any], text: str, flags: List[str], marked: bool) -> List[Any]:
    """Runs for new text. base: the w:rPr to start from. With markup in the text, only the markup decides."""
    runs = []
    i = 0
    while i < len(text):
        j = i
        while j < len(text) and flags[j] == flags[i]:
            j += 1
        r = _el("w:r")
        rpr = deepcopy(base) if base is not None else _el("w:rPr")
        for bad in ("rPrChange", "ins", "del"):
            for x in rpr.findall(W + bad):
                rpr.remove(x)
        if marked:
            for t in ("i", "iCs", "b", "bCs"):
                for x in rpr.findall(W + t):
                    rpr.remove(x)
        for t in ("b", "i"):
            if t in flags[i]:
                for x in rpr.findall(W + t) + rpr.findall(W + t + "Cs"):
                    rpr.remove(x)
                _put_rpr(rpr, t, None)
                _put_rpr(rpr, t + "Cs", None)
        if len(rpr):
            r.append(rpr)
        for part in re.split(r"([\t\n])", text[i:j]):
            if part == "\t":
                r.append(_el("w:tab"))
            elif part == "\n":
                r.append(_el("w:br"))
            elif part:
                t = _el("w:t")
                t.text = part
                t.set(XML_SPACE, "preserve")
                r.append(t)
        runs.append(r)
        i = j
    return runs


# =========================================================================== finding a place

def _width(s: Seg) -> int:
    return len(s.text) if s.kind == "t" else 1


def _split_at(ctx: Ctx, p: Any, pos: int) -> None:
    off = 0
    for s in ctx.segs(p):
        n = _width(s)
        if s.kind == "t" and off < pos < off + n:
            run = s.els[0]
            right = deepcopy(run)
            for r, txt in ((run, s.text[:pos - off]), (right, s.text[pos - off:])):
                r.find(W + "t").text = txt
                r.find(W + "t").set(XML_SPACE, "preserve")
            run.addnext(right)
            return
        off += n


def _between(ctx: Ctx, p: Any, a: int, b: int) -> List[Seg]:
    """The segments that exactly cover positions a..b (runs are split as needed)."""
    _split_at(ctx, p, b)
    _split_at(ctx, p, a)
    out, off = [], 0
    for s in ctx.segs(p):
        n = _width(s)
        if a <= off and off + n <= b:
            out.append(s)
        off += n
    return out


def _count(text: str, find: str) -> int:
    n, i = 0, text.find(find)
    while i >= 0:
        n, i = n + 1, text.find(find, i + 1)
    return n


def locate(ctx: Ctx, p: Any, find: str) -> Tuple[int, int]:
    """Positions of `find`, which must occur exactly once. Footnote marks may be written as [^n]."""
    if not find:
        raise EditError("The text to find is empty.")
    segs = ctx.segs(p)
    text = "".join(s.text for s in segs)
    n = _count(text, find)
    if n == 0:
        if find in "".join(s.text for s in segs if s.kind in "tc"):
            crossed = next((s.text for s in segs if s.kind == "ref"), None)
            raise EditError("This text crosses a footnote mark, field, link or tracked change. %sFields, links and "
                            "tracked changes can't be crossed: choose text before or after them." % (
                                "Include a footnote mark as read_file shows it, e.g. %s, in both the old and the new "
                                "text. " % crossed if crossed else ""))
        if find in "".join(s.inner if s.kind == "x" else s.text for s in segs):
            raise EditError("This text is inside or crosses a field, link or tracked change, so it can't be changed here. "
                            "Choose text that lies entirely before or after it.")
        raise EditError("Text not found in this paragraph. The paragraph reads: %r" % ctx.visible(p)[:600])
    if n > 1:
        raise EditError("This text occurs %d times in the paragraph; include more surrounding words." % n)
    start = text.index(find)
    end = start + len(find)
    # string offsets -> positions, where a mark or a tab counts as 1
    a = b = None
    soff = off = 0
    for s in segs:
        ln, w = len(s.text), _width(s)
        for want in ("a", "b"):
            x = start if want == "a" else end
            if soff <= x <= soff + ln:
                if s.kind == "t":
                    val = off + x - soff
                elif x == soff:
                    val = off
                elif x == soff + ln:
                    val = off + w
                else:
                    raise EditError("The text to find must contain whole footnote marks, e.g. [^12].")
                if want == "a":
                    a = val          # the last match wins: start behind a mark that ends here
                elif b is None:
                    b = val          # the first match wins: end before a mark that starts here
        soff += ln
        off += w
    assert a is not None and b is not None
    return a, b


def place_after(ctx: Ctx, p: Any, after: str) -> Tuple[str, Any]:
    """Where a footnote mark goes: directly behind the last character of `after` (unique in the paragraph)."""
    if not after:
        raise EditError("'after' is needed: the exact words in that paragraph behind which the mark goes.")
    segs = ctx.segs(p)
    with_marks = bool(MARK.search(after))
    shown = [(s.inner if s.kind == "x" else ("" if s.kind == "ref" and not with_marks else s.text)) for s in segs]
    text = "".join(shown)
    n = _count(text, after)
    if n == 0:
        raise EditError("Text not found in this paragraph. The paragraph reads: %r" % ctx.visible(p)[:600])
    if n > 1:
        raise EditError("This text occurs %d times in the paragraph; include more surrounding words." % n)
    end = text.index(after) + len(after)
    off = pos = 0
    for s, t in zip(segs, shown):
        if off < end <= off + len(t):
            if s.kind == "x":
                if end < off + len(t):
                    raise EditError("This place is inside a field, link or tracked change. Choose words that end "
                                    "before or after it.")
                return "after", _behind_marks(s.els[-1])
            cut = pos + (end - off if s.kind == "t" else 1)
            _split_at(ctx, p, cut)
            return _place(ctx, p, cut)
        off += len(t)
        pos += _width(s)
    raise EditError("Text not found in this paragraph.")


def _behind_marks(el: Any) -> Any:
    """Step over the bookmark ends that directly follow, so a bookmark keeps its content."""
    while el.getnext() is not None and el.getnext().tag == W + "bookmarkEnd":
        el = el.getnext()
    return el


def _place(ctx: Ctx, p: Any, pos: int) -> Tuple[str, Any]:
    off, segs = 0, ctx.segs(p)
    for s in segs:
        off += _width(s)
        if off == pos:
            return "after", (_behind_marks(s.els[-1]) if s.kind == "ref" else s.els[-1])
    if segs:
        return "before", segs[0].els[0]
    if len(p):
        return "after", p[-1]
    return "in", p


def _put(where: Tuple[str, Any], els: List[Any]) -> None:
    how, el = where
    if how == "in":
        el.extend(els)
    elif how == "before":
        for x in els:
            el.addprevious(x)
    else:
        for x in reversed(els):
            el.addnext(x)


# =========================================================================== replacing text

def _diff(old: str, new: str) -> List[Tuple[int, int, int, int, bool]]:
    """Word-wise: (old from, old to, new from, new to, equal)."""
    words = re.compile(r"\w+|\s+|[^\w\s]")
    a, b = words.findall(old), words.findall(new)
    ao, bo = [0], [0]
    for x in a:
        ao.append(ao[-1] + len(x))
    for x in b:
        bo.append(bo[-1] + len(x))
    ops = [(t == "equal", i1, i2, j1, j2) for t, i1, i2, j1, j2 in
           difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes()]
    same = sum(len(a[k]) for eq, i1, i2, _, _ in ops if eq for k in range(i1, i2) if a[k][0].isalnum())
    total = sum(len(x) for x in a if x[0].isalnum())
    if total and same < total * 0.4:
        # mostly new wording: keep only what is the same at both ends, instead of a patchwork
        n = min(len(a), len(b))
        i = next((k for k in range(n) if a[k] != b[k]), n)
        j = next((k for k in range(n - i) if a[-1 - k] != b[-1 - k]), n - i)
        ops = [(True, 0, i, 0, i), (False, i, len(a) - j, i, len(b) - j), (True, len(a) - j, len(a), len(b) - j, len(b))]
    out: List[List[Any]] = []
    for k, (eq, i1, i2, j1, j2) in enumerate(ops):
        if i1 == i2 and j1 == j2:
            continue
        if eq and 0 < k < len(ops) - 1 and not "".join(a[i1:i2]).strip():
            eq = False           # a lone space between two changes belongs to them
        if out and not eq and not out[-1][4]:
            out[-1][1], out[-1][3] = ao[i2], bo[j2]
        else:
            out.append([ao[i1], ao[i2], bo[j1], bo[j2], eq])
    return [tuple(x) for x in out]  # type: ignore[misc]


def replace_text(ctx: Ctx, p: Any, find: str, new: str) -> None:
    start, end = locate(ctx, p, find)
    replace_at(ctx, p, start, end, new)


def replace_at(ctx: Ctx, p: Any, start: int, end: int, new: str) -> None:
    plain, flags, marked = parse_markup(new)
    segs = _between(ctx, p, start, end)
    if any(s.kind == "x" for s in segs):
        raise EditError("This text crosses a field, link or tracked change. Choose text before or after it.")
    old_marks = [s.text for s in segs if s.kind == "ref"]
    new_marks = [m.group(0) for m in MARK.finditer(plain)]
    if old_marks != new_marks:
        missing = [m for m in old_marks if m not in new_marks]
        extra = [m for m in new_marks if m not in old_marks]
        if missing:
            raise EditError("The new text must contain the footnote mark %s where it should stand (to delete the "
                            "footnote, use footnote_delete)." % ", ".join(missing))
        if extra:
            raise EditError("The new text contains %s, which is not in the old text. Use footnote_insert or "
                            "footnote_move." % ", ".join(extra))
        raise EditError("The footnote marks must stay in the same order, each once: %s." % " ".join(old_marks))
    # texts without marks, and where the marks stand in them
    old, old_at = "", []
    for s in segs:
        if s.kind == "ref":
            old_at.append(len(old))
        else:
            old += s.text
    fresh, fresh_flags, new_at, last = "", [], [], 0  # type: ignore[var-annotated]
    for m in MARK.finditer(plain):
        fresh += plain[last:m.start()]
        fresh_flags += flags[last:m.start()]
        new_at.append(len(fresh))
        last = m.end()
    fresh += plain[last:]
    fresh_flags += flags[last:]
    if old == fresh and old_at == new_at and not marked:
        raise EditError("The new text is the same as the old one.")

    def pos(x: int, behind: bool) -> int:
        """old offset -> position in the paragraph, before or behind the marks standing there"""
        return start + x + sum(1 for o in old_at if o < x or (behind and o == x))

    ops = _diff(old, fresh)
    # which marks have to move? (in tracked mode: refuse before anything is touched)
    moves = []
    for k, (o, d) in enumerate(zip(old_at, new_at)):
        fits = any((x1 <= o <= x2 and y1 <= d <= y2) and (not eq or d - y1 == o - x1) for x1, x2, y1, y2, eq in ops)
        if not fits:
            moves.append(k)
    if moves and ctx.tracked:
        raise EditError("Moving the footnote mark %s to other words can't be recorded as a tracked change. Keep it "
                        "between the same words, or ask the user for mode 'direct'." % old_marks[moves[0]])

    # from right to left, so earlier positions stay valid
    for x1, x2, y1, y2, eq in reversed(ops):
        if eq:
            if marked:
                i = x2
                while i > x1:       # equal words that the markup wants italic or bold
                    f = fresh_flags[y1 + i - 1 - x1]
                    j = i
                    while j > x1 and fresh_flags[y1 + j - 1 - x1] == f and (j == i or j not in old_at):
                        j -= 1
                    if f:
                        for s in _between(ctx, p, pos(j, True), pos(i, False)):
                            ctx.set_format(s.els[0], {t: "1" for t in f})
                    i = j
            continue
        mine = [k for k, o in enumerate(old_at) if x1 <= o <= x2]
        cuts_old = [x1] + [old_at[k] for k in mine] + [x2]
        cuts_new = [y1]
        for k in mine:
            cuts_new.append(min(max(new_at[k], cuts_new[-1]), y2))
        cuts_new.append(y2)
        for piece in range(len(mine), -1, -1):
            shift = sum(1 for o in old_at if o < x1) + piece
            a, b = start + cuts_old[piece] + shift, start + cuts_old[piece + 1] + shift
            y, z = cuts_new[piece], cuts_new[piece + 1]
            _swap(ctx, p, a, b, fresh[y:z], fresh_flags[y:z], marked)
    for k in moves:
        run = next(s.els[0] for s in ctx.segs(p) if s.kind == "ref" and s.text == old_marks[k])
        taken = _take(ctx, run)
        chars, want, off = 0, None, 0
        for s in ctx.segs(p) + [Seg("t", [], "")]:
            if off >= start:
                earlier = s.kind == "ref" and s.text in old_marks[:k]
                if chars == new_at[k] and not earlier:
                    want = off
                    break
                if s.kind in "tc" and chars < new_at[k] < chars + _width(s):
                    want = off + new_at[k] - chars
                    break
                chars += _width(s) if s.kind in "tc" else 0
            off += _width(s)
        assert want is not None
        _split_at(ctx, p, want)
        _put(_place(ctx, p, want), taken)


def _swap(ctx: Ctx, p: Any, a: int, b: int, new: str, flags: List[str], marked: bool) -> None:
    """Replace positions a..b (text only) by new text with fitting formatting."""
    if a == b and not new:
        return
    olds = _between(ctx, p, a, b) if b > a else []
    if not olds:
        _split_at(ctx, p, a)
    base = None
    if new:
        if olds:
            looks = {ctx.emphasis(s.els[0]) for s in olds if s.text.strip()}
            pick = min(olds, key=lambda s: (sum(map(bool, ctx.emphasis(s.els[0]))), -len(s.text))) if len(looks) > 1 \
                else max(olds, key=lambda s: len(s.text.strip()))
            if len(looks) > 1 and not marked:
                ctx.warnings.append("The replaced words %r had mixed formatting. The new words %r are now plain; if a part "
                                    "should be italic, bold etc., use op 'format'." % (
                                        "".join(s.text for s in olds)[:80], new[:80]))
            base = pick.els[0].find(W + "rPr")
        else:
            left = right = None
            off = 0
            for s in ctx.segs(p):
                off += _width(s)
                if s.kind == "t":
                    if off <= a:
                        left = s
                    elif right is None:
                        right = s
            sides = [s for s in (left, right) if s is not None]
            if sides:
                base = min(sides, key=lambda s: sum(map(bool, ctx.emphasis(s.els[0])))).els[0].find(W + "rPr")
    runs = _new_runs(base, new, flags, marked)
    if olds:
        where: Tuple[str, Any] = ("after", olds[-1].els[-1])
    else:
        where = _place(ctx, p, a)
    if ctx.tracked:
        for s in olds:
            w = ctx.rev.mark("w:del")
            _to_deleted(s.els[0])
            where = ("after", _wrap(s.els[0], w))
        if runs:
            ins = ctx.rev.mark("w:ins")
            ins.extend(runs)
            _put(where, [ins])
    else:
        _put(where, runs)
        for s in olds:
            s.els[0].getparent().remove(s.els[0])


# =========================================================================== formatting

def format_wishes(fmt: Any) -> Dict[str, str]:
    if not isinstance(fmt, dict) or not fmt:
        raise EditError("'format' is needed, e.g. {\"italic\": true}.")
    want: Dict[str, str] = {}
    for key, val in fmt.items():
        if key in TOGGLES or key == "underline":
            if not isinstance(val, bool):
                raise EditError("%s must be true or false." % key)
            want["u" if key == "underline" else TOGGLES[key][0]] = ("single" if key == "underline" else "1") if val else ""
        elif key == "position":
            if val not in ("superscript", "subscript", "normal"):
                raise EditError("position must be superscript, subscript or normal.")
            want["vertAlign"] = "" if val == "normal" else val
        elif key == "highlight":
            if val != "none" and val not in HIGHLIGHTS:
                raise EditError("Unknown highlight colour %r. Use one of: %s, none." % (val, ", ".join(HIGHLIGHTS)))
            want["highlight"] = "" if val == "none" else val
        else:
            raise EditError("Unknown format %r." % key)
    return want


def format_text(ctx: Ctx, p: Any, find: str, fmt: Any) -> None:
    want = format_wishes(fmt)
    a, b = locate(ctx, p, find)
    segs = _between(ctx, p, a, b)
    if any(s.kind == "x" for s in segs):
        raise EditError("This text crosses a field, link or tracked change. Choose text before or after it.")
    changed = False
    for s in segs:
        if s.kind != "ref":
            changed = ctx.set_format(s.els[0], want) or changed
    if not changed:
        raise EditError("This text already has that formatting.")


# =========================================================================== footnotes

def _instructions(ctx: Ctx) -> str:
    """All field codes of the document, to see which bookmarks cross-references use."""
    from lxml import etree
    roots = [ctx.doc.element.body] + ([ctx.root] if ctx.root is not None else [])
    for rel in ctx.doc.part.rels.values():
        if not rel.is_external and rel.reltype.rsplit("/", 1)[-1] in ("endnotes", "header", "footer"):
            part = rel.target_part
            roots.append(part.element if hasattr(part, "element") else etree.fromstring(part.blob))
    out = []
    for root in roots:
        for p in root.iter(W + "p"):
            out.append("".join(t.text or "" for t in p.iter(W + "instrText", W + "delInstrText")))
            out.extend(f.get(W + "instr") or "" for f in p.iter(W + "fldSimple"))
    return "\n".join(out)


def _crossref_names(ctx: Ctx) -> List[str]:
    return re.findall(r'\bNOTEREF\s+"?([^\s"\\]+)', _instructions(ctx))


def _crossref(ctx: Ctx, ref: Any) -> Optional[Tuple[str, Any]]:
    """The bookmark through which a NOTEREF field points at this mark: (name, bookmarkStart)."""
    names = set(_crossref_names(ctx))
    if not names:
        return None
    open_: Dict[str, Any] = {}
    for el in ctx.doc.element.body.iter(W + "bookmarkStart", W + "bookmarkEnd", W + "footnoteReference"):
        if el.tag == W + "bookmarkStart" and el.get(W + "name") in names:
            open_[el.get(W + "id")] = el
        elif el.tag == W + "bookmarkEnd":
            open_.pop(el.get(W + "id"), None)
        elif el.tag == W + "footnoteReference":
            if el is ref:
                for start in open_.values():
                    return start.get(W + "name"), start
            open_.clear()        # a cross-reference means the first mark in its bookmark
    return None


def _own_run(ref: Any) -> Any:
    """The run of a mark, with nothing but the mark in it."""
    run = ref.getparent()
    p = run.getparent()
    if p is not None and p.tag == W + "p":
        _split_runs(p)
    return ref.getparent()


def _take(ctx: Ctx, run: Any) -> List[Any]:
    """Take a mark out of its paragraph together with the bookmarks that enclose only this mark."""
    group = [run]
    while True:
        a, b = group[0].getprevious(), group[-1].getnext()
        if a is not None and b is not None and a.tag == W + "bookmarkStart" and b.tag == W + "bookmarkEnd" \
                and a.get(W + "id") == b.get(W + "id"):
            group = [a] + group + [b]
        else:
            break
    cross = _crossref(ctx, run.find(W + "footnoteReference"))
    if cross and not any(x is cross[1] for x in group):
        raise EditError("A cross-reference field points at this footnote through a bookmark that also covers other text. "
                        "Move it in Word instead, so the cross-reference is not lost.")
    for x in group:
        x.getparent().remove(x)
    return group


def _alive(ctx: Ctx, el: Any) -> bool:
    """Still in the document, i.e. not removed by an earlier edit of this call."""
    while el is not None and el is not ctx.doc.element:
        el = el.getparent()
    return el is not None


def _note(ctx: Ctx, e: dict) -> Tuple[int, Any, Any]:
    n = e.get("footnote")
    if not isinstance(n, int) or isinstance(n, bool) or not 1 <= n <= len(ctx.refs):
        raise EditError("Footnote %r does not exist (%s)." % (n, "1-%d" % len(ctx.refs) if ctx.refs else "the document has none"))
    ref = ctx.refs[n - 1]
    if not _alive(ctx, ref):
        raise EditError("Footnote %d was already deleted in this call." % n)
    note = None
    if ctx.root is not None:
        note = next((f for f in ctx.root.iter(W + "footnote") if f.get(W + "id") == ref.get(W + "id")), None)
    if note is None:
        raise EditError("Footnote %d has no text in this file (damaged footnote). Repair it in Word first." % n)
    if _in(ref, (W + "del", W + "moveFrom")):
        raise EditError("Footnote %d is already marked as deleted (tracked change)." % n)
    return n, ref, note


def _note_para(ctx: Ctx, n: int, note: Any, find: str) -> Any:
    """The paragraph of a footnote that contains `find`."""
    paras = list(note.iter(W + "p"))
    hits = [p for p in paras if find and find in "".join(s.text for s in ctx.segs(p))]
    if len(hits) > 1:
        raise EditError("This text occurs in %d paragraphs of footnote %d; include more surrounding words." % (len(hits), n))
    return hits[0] if hits else paras[0]


def note_rewrite(ctx: Ctx, n: int, note: Any, text: str) -> None:
    paras = list(note.iter(W + "p"))
    if len(paras) != 1:
        raise EditError("Footnote %d has %d paragraphs. Change it passage by passage with 'find' and 'replace'." % (n, len(paras)))
    segs = ctx.segs(paras[0])
    body = [s for s in segs if not (s.kind == "x" and s.els[0].find(W + "footnoteRef") is not None)]
    if any(s.kind == "x" for s in body):
        raise EditError("Footnote %d contains a field (e.g. a citation), link or tracked change that would be lost. Change "
                        "only the words around it, with 'find' and 'replace'." % n)
    if not text.strip():
        raise EditError("The new footnote text is empty. To remove the footnote, use footnote_delete.")
    if MARK.search(text):
        raise EditError("A footnote can't contain a footnote mark like %s." % MARK.search(text).group(0))
    old = "".join(s.text for s in body)
    core = old.strip()
    if core:
        replace_text(ctx, paras[0], core, text.strip())
    else:
        plain, flags, marked = parse_markup(text.strip())
        runs = _new_runs(None, ("" if old else " ") + plain, ([] if old else [""]) + flags, marked)
        if ctx.tracked:
            ins = ctx.rev.mark("w:ins")
            ins.extend(runs)
            runs = [ins]
        last = segs[-1].els[-1] if segs else None
        _put(("after", last) if last is not None else ("after", paras[0][-1]) if len(paras[0]) else ("in", paras[0]), runs)


def _ensure_notes(ctx: Ctx) -> None:
    """footnotes.xml with relationship, content type, separators and styles, if the document has none."""
    if ctx.root is None:
        from docx.opc.packuri import PackURI
        from docx.opc.part import Part
        from docx.oxml.ns import nsdecls
        xml = ('<w:footnotes %s>'
               '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'
               '</w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
               '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" '
               'w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote></w:footnotes>'
               % nsdecls("w")).encode()
        ctx.part = Part(PackURI("/word/footnotes.xml"), CT_NOTES, xml, ctx.doc.part.package)
        ctx.doc.part.relate_to(ctx.part, REL_NOTES)
        ctx.root = _notes_root(ctx.part)
        settings = ctx.doc.settings.element
        if settings.find(W + "footnotePr") is None:
            pr = _el("w:footnotePr")
            pr.append(_el("w:footnote", id="-1"))
            pr.append(_el("w:footnote", id="0"))
            later = {W + t for t in ("endnotePr", "compat", "docVars", "rsids", "attachedSchema", "themeFontLang",
                                     "clrSchemeMapping", "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures",
                                     "forceUpgrade", "captions", "readModeInkLockDown", "smartTagType", "shapeDefaults",
                                     "doNotEmbedSmartTags", "decimalSymbol", "listSeparator")}
            spot = next((k for k in settings if k.tag in later or "officeDocument/2006/math" in str(k.tag)
                         or "schemaLibrary" in str(k.tag)), None)
            if spot is not None:
                spot.addprevious(pr)
            else:
                settings.append(pr)


def _note_style(ctx: Ctx, name: str) -> str:
    """Style id of 'footnote text' / 'footnote reference' (ids are localised, e.g. 'Funotenzeichen'); made if missing."""
    for sid, st in ctx.styles.items():
        nm = st.find(W + "name")
        if nm is not None and (nm.get(W + "val") or "").lower() == name:
            return sid
    char = name.endswith("reference")
    sid = "FootnoteReference" if char else "FootnoteText"
    while sid in ctx.styles:
        sid += "1"
    st = _el("w:style", type="character" if char else "paragraph", styleId=sid)
    st.append(_el("w:name", val=name))
    default = next((i for i, s in ctx.styles.items() if s.get(W + "default") in ("1", "true")
                    and s.get(W + "type") == ("character" if char else "paragraph")), None)
    if default:
        st.append(_el("w:basedOn", val=default))
    st.append(_el("w:uiPriority", val="99"))
    st.append(_el("w:unhideWhenUsed"))
    rpr = _el("w:rPr")
    if char:
        rpr.append(_el("w:vertAlign", val="superscript"))
    else:
        ppr = _el("w:pPr")
        ppr.append(_el("w:spacing", after="0", line="240", lineRule="auto"))
        st.append(ppr)
        rpr.append(_el("w:sz", val="20"))
        rpr.append(_el("w:szCs", val="20"))
    st.append(rpr)
    ctx.doc.styles.element.append(st)
    ctx.styles[sid] = st
    return sid


def _mark_rpr(ctx: Ctx, sample: Optional[Any]) -> Any:
    """Formatting of a footnote number, like the others in the document."""
    rpr = _el("w:rPr")
    old = sample.find(W + "rPr") if sample is not None else None
    if old is not None:
        for k in old:
            if k.tag in tuple(W + t for t in ("rStyle", "rFonts", "color", "position", "sz", "szCs", "vertAlign")):
                rpr.append(deepcopy(k))
    if rpr.find(W + "rStyle") is None and rpr.find(W + "vertAlign") is None:
        rpr.insert(0, _el("w:rStyle", val=_note_style(ctx, "footnote reference")))
    return rpr


def note_insert(ctx: Ctx, p: Any, after: str, text: str) -> Any:
    if not text.strip():
        raise EditError("footnote_insert needs 'text' (the footnote).")
    if MARK.search(text):
        raise EditError("A footnote can't contain a footnote mark like %s." % MARK.search(text).group(0))
    plain, flags, marked = parse_markup(text.strip())
    where = place_after(ctx, p, after)
    _ensure_notes(ctx)
    # look and spacing come from an existing footnote
    sample = next((f for r in ctx.refs for f in ctx.root.iter(W + "footnote")
                   if f.get(W + "id") == r.get(W + "id") and f.find(W + "p") is not None), None)
    sp = sample.find(W + "p") if sample is not None else None
    newp = _el("w:p")
    ppr = _el("w:pPr")
    gap, base, inner = " ", None, None
    if sp is not None:
        if sp.find(W + "pPr") is not None:
            ppr = deepcopy(sp.find(W + "pPr"))
            for bad in ("rPr", "pPrChange", "sectPr"):
                for x in ppr.findall(W + bad):
                    ppr.remove(x)
        segs = ctx.segs(sp)
        k = next((i for i, s in enumerate(segs) if s.kind == "x" and s.els[0].find(W + "footnoteRef") is not None), None)
        if k is not None:
            inner = segs[k].els[0]
            rest = "".join(s.text for s in segs[k + 1:])
            gap = rest[:len(rest) - len(rest.lstrip())] if rest else " "
            texts = [s for s in segs[k + 1:] if s.kind == "t"]
            if texts:
                src = max(texts, key=lambda s: len(s.text)).els[0].find(W + "rPr")
                if src is not None:
                    base = _el("w:rPr")
                    for x in src:
                        if x.tag in tuple(W + t for t in ("rFonts", "color", "sz", "szCs")):
                            base.append(deepcopy(x))
    else:
        ppr.append(_el("w:pStyle", val=_note_style(ctx, "footnote text")))
    if len(ppr):
        newp.append(ppr)
    ref_run = _el("w:r")
    ref_run.append(_mark_rpr(ctx, inner))
    ref_run.append(_el("w:footnoteRef"))
    runs = [ref_run] + _new_runs(base, gap + plain, [""] * len(gap) + flags, marked)
    if ctx.tracked:
        ins = ctx.rev.mark("w:ins")
        ins.extend(runs)
        newp.append(ins)
        _mark_paragraph(newp, ctx.rev.mark("w:ins"))
    else:
        newp.extend(runs)
    ids = [int(f.get(W + "id")) for f in ctx.root.iter(W + "footnote")] + \
          [int(r.get(W + "id")) for r in ctx.doc.element.body.iter(W + "footnoteReference")]
    nid = str(max(ids + [0]) + 1)
    note = _el("w:footnote", id=nid)
    note.append(newp)
    ctx.root.append(note)
    run = _el("w:r")
    run.append(_mark_rpr(ctx, next((r.getparent() for r in ctx.refs), None)))
    ref = _el("w:footnoteReference", id=nid)
    run.append(ref)
    if ctx.tracked:
        ins = ctx.rev.mark("w:ins")
        ins.append(run)
        _put(where, [ins])
    else:
        _put(where, [run])
    return ref


def note_delete(ctx: Ctx, n: int, ref: Any, note: Any) -> None:
    cross = _crossref(ctx, ref)
    if cross:
        raise EditError("A cross-reference field in the document points at footnote %d. Remove or change that "
                        "cross-reference in Word first; deleting the footnote would break it." % n)
    run = _own_run(ref)
    if ctx.tracked:
        _wrap(run, ctx.rev.mark("w:del"))
        for r in list(note.iter(W + "r")):
            if not _in(r, (W + "del",)):
                _to_deleted(r)
                _wrap(r, ctx.rev.mark("w:del"))
        return
    if len([k for k in run if k.tag != W + "rPr"]) > 1:
        run.remove(ref)              # shares its run with text (inside a link or tracked insertion)
    else:
        parent = run.getparent()
        parent.remove(run)
        if parent.tag == W + "ins" and not len(parent):
            parent.getparent().remove(parent)
    note.getparent().remove(note)


def note_move(ctx: Ctx, n: int, ref: Any, p: Any, after: str) -> None:
    if ctx.tracked:
        raise EditError("Moving a footnote can't be recorded cleanly as a tracked change (it would count twice until "
                        "accepted). Ask the user whether to move it with mode 'direct', in a call of its own.")
    run = _own_run(ref)
    if run.getparent().tag != W + "p":
        raise EditError("Footnote %d stands inside a tracked change, link or field. Accept the change first, or move the "
                        "footnote in Word." % n)
    home, back = run.getparent(), run.getnext()
    group = _take(ctx, run)
    try:
        where = place_after(ctx, p, after)
    except EditError:
        if back is not None and back.getparent() is home:
            back.addprevious(run)
        raise
    _put(where, group)


# =========================================================================== fixed references such as "(Anm. 34)"

_FIXED = re.compile(r"(?<!\w)(?:Anm(?:\.|erkung(?:en)?)|Fn\.?|Fu(?:ss|ß)noten?|footnotes?|notes?|nbp)\s*"
                    r"(\d+(?:\s*(?:,|/|–|-|und|u\.|bis|et|and|à)\s*\d+)*)(?!\d)", re.I)


def fixed_numbers(text: str) -> List[Tuple[int, int, str, set]]:
    out = []
    for m in _FIXED.finditer(text):
        nums: set = set()
        toks = re.findall(r"\d+|–|-|bis|à", m.group(1))
        for k, t in enumerate(toks):
            if t.isdigit():
                nums.add(int(t))
            elif 0 < k < len(toks) - 1 and toks[k - 1].isdigit() and toks[k + 1].isdigit():
                a, b = int(toks[k - 1]), int(toks[k + 1])
                if a < b <= a + 200:
                    nums.update(range(a, b + 1))
        out.append((m.start(), m.end(), m.group(0), nums))
    return out


def _accepted(refs: List[Any]) -> Dict[str, int]:
    """w:id -> number once tracked deletions are accepted."""
    live = [r for r in refs if not _in(r, (W + "del", W + "moveFrom"))]
    return {r.get(W + "id"): n for n, r in enumerate(live, 1)}


def _visible(refs: List[Any]) -> Dict[str, int]:
    return {r.get(W + "id"): n for n, r in enumerate(refs, 1)}


def _stale_references(ctx: Ctx, before: Dict[str, int], after: Optional[Dict[str, int]] = None) -> Optional[dict]:
    after = _accepted(note_refs(ctx.doc)) if after is None else after
    if all(after.get(i) == n for i, n in before.items()):
        return None
    shown = {ctx.labels["footnote", i]: after.get(i) for i, n in before.items() if after.get(i) != n}
    affected = {int(k): v for k, v in shown.items()}
    places = []
    units = [("¶%d" % i, p) for i, p in enumerate(office._word_paragraphs(ctx.doc))]
    if ctx.root is not None:
        by_id = {f.get(W + "id"): f for f in ctx.root.iter(W + "footnote")}
        for n, r in enumerate(note_refs(ctx.doc), 1):
            if r.get(W + "id") in by_id:
                units.extend(("footnote %d" % n, p) for p in by_id[r.get(W + "id")].iter(W + "p"))
    for where, p in units:
        text = "".join(t.text or "" for t in p.iter(W + "t"))
        for a, b, words, nums in fixed_numbers(text):
            hit = sorted(nums & set(affected))
            if hit:
                places.append("%s: …%s… (%s)" % (where, " ".join(text[max(0, a - 40):b + 5].split()), ", ".join(
                    "%d is now %d" % (h, affected[h]) if affected[h] else "%d is deleted" % h for h in hit)))
    res: Dict[str, Any] = {}
    if places:
        res["note"] = ("Footnote numbers changed. These typed references may now point to the wrong footnote; NOTHING was "
                       "changed there automatically. Some may mean footnotes in other works. Places use the new numbers.")
        if ctx.tracked:
            res["note"] += " (The new numbers apply once the tracked changes are accepted.)"
        res["places"] = places[:150]
        if len(places) > 150:
            res["more"] = "%d further places are not listed." % (len(places) - 150)
    if _crossref_names(ctx):
        res["cross_references"] = "Word's own cross-reference fields follow along; update them in Word with Ctrl/Cmd+A, F9."
    return res or None


# =========================================================================== the edit_word operations

OPS = ("replace", "format", "insert_after", "insert_before", "delete_paragraph",
       "format_paragraph", "move_paragraph", "split_paragraph", "merge_paragraphs",
       "footnote_replace", "footnote_insert", "footnote_delete", "footnote_move")


def _para(ctx: Ctx, e: dict) -> Any:
    i = e.get("paragraph")
    if not isinstance(i, int) or isinstance(i, bool) or not 0 <= i < len(ctx.paras):
        raise EditError("Paragraph %r does not exist (0-%d)." % (i, len(ctx.paras) - 1))
    if not _alive(ctx, ctx.paras[i]):
        raise EditError("Paragraph %d was already deleted in this call." % i)
    return ctx.paras[i]


def _insert_paragraph(ctx: Ctx, p: Any, e: dict) -> None:
    text = e.get("text") or ""
    if not text:
        raise EditError("insert needs text")
    if MARK.search(text):
        raise EditError("New text can't contain a footnote mark like %s. Insert the paragraph first, then use "
                        "footnote_insert in a second call." % MARK.search(text).group(0))
    plain, flags, marked = parse_markup(text)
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
        ps.set(W + "val", office._style_id(ctx.doc, e["style"]))
        num = ppr.find(W + "numPr")
        if num is not None:
            ppr.remove(num)
    texts = [s for s in ctx.segs(p) if s.kind == "t" and s.text.strip()]
    # the look of the paragraph, not of a single italic word at its start
    base = min(texts, key=lambda s: sum(map(bool, ctx.emphasis(s.els[0])))).els[0].find(W + "rPr") if texts else None
    runs = _new_runs(base, plain, flags, marked)
    if ctx.tracked:
        ins = ctx.rev.mark("w:ins")
        ins.extend(runs)
        newp.append(ins)
        _mark_paragraph(newp, ctx.rev.mark("w:ins"))
    else:
        newp.extend(runs)
    if e["op"] == "insert_after":
        p.addnext(newp)
    else:
        p.addprevious(newp)


def _delete_paragraph(ctx: Ctx, p: Any) -> None:
    ppr = p.find(W + "pPr")
    if ppr is not None and ppr.find(W + "sectPr") is not None:
        raise EditError("This paragraph ends a section (page layout); delete it in Word instead.")
    if ctx.tracked:
        for r in list(p.iter(W + "r")):
            if r.getparent().tag == W + "del":
                continue
            _to_deleted(r)
            _wrap(r, ctx.rev.mark("w:del"))
        _mark_paragraph(p, ctx.rev.mark("w:del"))
        return
    if p.find(".//" + W + "footnoteReference") is not None:
        raise EditError("This paragraph has footnotes; move or delete them first (footnote_move, footnote_delete), or "
                        "delete the paragraph with mode 'tracked', so no footnote is lost by accident.")
    if p.getparent().tag == W + "tc" and len(p.getparent().findall(W + "p")) == 1:
        raise EditError("This is the only paragraph of a table cell; replace its text instead.")
    p.getparent().remove(p)


def finish(ctx: Ctx) -> bytes:
    from lxml import etree
    if ctx.notes_changed and ctx.root is not None:
        ctx.part._blob = etree.tostring(ctx.root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return office._save(ctx.doc)


def edit(data: bytes, edits: List[dict], mode: str, author: str, info: Optional[dict] = None) -> Tuple[bytes, List[str]]:
    if mode not in ("direct", "tracked"):
        raise EditError("mode must be 'direct' or 'tracked' (ask the user which one).")
    if not edits:
        raise EditError("No edits given.")
    import wordstruct
    doc = office._open_docx(data)
    ctx = Ctx(doc, mode, author)
    before = _accepted(ctx.refs)
    done: List[str] = []
    for n, e in enumerate(edits, 1):
        op = e.get("op")
        if e.get("footnote") is not None or op == "footnote_insert":
            ctx.notes_changed = True
        try:
            if op == "replace":
                replace_text(ctx, _para(ctx, e), e.get("find") or "", e.get("replace") or "")
                done.append("¶%d: replaced %r with %r" % (e["paragraph"], e.get("find"), e.get("replace") or ""))
            elif op == "format":
                find = e.get("find") or ""
                if e.get("footnote") is not None:
                    if e.get("paragraph") is not None:
                        raise EditError("Give either paragraph or footnote, not both.")
                    k, _, note = _note(ctx, e)
                    p, where = _note_para(ctx, k, note, find), "footnote %d" % k
                else:
                    p, where = _para(ctx, e), "¶%s" % e.get("paragraph")
                format_text(ctx, p, find, e.get("format"))
                done.append("%s: formatted %r: %s" % (where, find, ", ".join("%s=%s" % kv for kv in e["format"].items())))
            elif op in ("insert_after", "insert_before"):
                _insert_paragraph(ctx, _para(ctx, e), e)
                done.append("¶%d: inserted a paragraph %s" % (e["paragraph"], op.split("_")[1]))
            elif op == "delete_paragraph":
                _delete_paragraph(ctx, _para(ctx, e))
                done.append("¶%d: deleted the paragraph" % e["paragraph"])
            elif op == "format_paragraph":
                wordstruct.format_paragraph(ctx, _para(ctx, e), e.get("style"), e.get("layout"))
                done.append("¶%d: paragraph format %s" % (e["paragraph"], ", ".join(
                    "%s=%s" % kv for kv in [*([("style", e["style"])] if e.get("style") else []), *(e.get("layout") or {}).items()])))
            elif op == "move_paragraph":
                last = _para(ctx, {"paragraph": e["through"]}) if e.get("through") is not None else _para(ctx, e)
                k = wordstruct.move_paragraphs(ctx, _para(ctx, e), last, _para(ctx, {"paragraph": e.get("to")}),
                                               e.get("side") == "before")
                done.append("¶%d%s: moved %s ¶%d" % (e["paragraph"], " and %d more" % (k - 1) if k > 1 else "",
                                                     "before" if e.get("side") == "before" else "behind", e["to"]))
            elif op == "split_paragraph":
                wordstruct.split_paragraph(ctx, _para(ctx, e), e.get("after") or "")
                done.append("¶%d: split after %r" % (e["paragraph"], e["after"]))
            elif op == "merge_paragraphs":
                wordstruct.merge_next(ctx, _para(ctx, e))
                done.append("¶%d: joined with the next paragraph" % e["paragraph"])
            elif op == "footnote_replace":
                k, _, note = _note(ctx, e)
                if e.get("find"):
                    if e.get("text"):
                        raise EditError("Give either find and replace (part of the footnote) or text (the whole footnote).")
                    p = _note_para(ctx, k, note, e["find"])
                    replace_text(ctx, p, e["find"], e.get("replace") or "")
                    done.append("footnote %d: replaced %r with %r" % (k, e["find"], e.get("replace") or ""))
                else:
                    note_rewrite(ctx, k, note, e.get("text") or "")
                    done.append("footnote %d: new text %r" % (k, e.get("text")))
            elif op == "footnote_insert":
                ctx.inserted[len(done)] = note_insert(ctx, _para(ctx, e), e.get("after") or "", e.get("text") or "")
                done.append("¶%d: inserted footnote %%d after %r" % (e["paragraph"], e.get("after")))
            elif op == "footnote_delete":
                k, ref, note = _note(ctx, e)
                note_delete(ctx, k, ref, note)
                done.append("footnote %d: deleted" % k)
            elif op == "footnote_move":
                k, ref, note = _note(ctx, e)
                note_move(ctx, k, ref, _para(ctx, e), e.get("after") or "")
                done.append("footnote %d: moved to ¶%d after %r" % (k, e["paragraph"], e.get("after")))
            else:
                raise EditError("Unknown op %r (use %s)." % (op, ", ".join(OPS)))
        except EditError as err:
            raise EditError("Edit %d (%s): %s Nothing was saved." % (n, op, err))
    final = {r.get(W + "id"): k for k, r in enumerate(note_refs(doc), 1)}
    for i, ref in ctx.inserted.items():
        done[i] = done[i].replace("footnote %d", "footnote %d" % final[ref.get(W + "id")], 1)
    if info is not None:
        if ctx.warnings:
            info["warnings"] = ctx.warnings
        stale = _stale_references(ctx, before)
        if stale:
            info["check_references"] = stale
    return finish(ctx), done
