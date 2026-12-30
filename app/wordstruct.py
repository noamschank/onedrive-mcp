"""Word: paragraph layout; move, split and merge paragraphs; show formatting; compare two documents;
check references such as "Meier (Anm. 12)" and "a. a. O.".
"""

from __future__ import annotations

import re
from copy import deepcopy
from difflib import SequenceMatcher
from typing import Any, Callable, Dict, List, Optional, Tuple

import office
import wordedit
from office import W, EditError, _el, _mark_paragraph
from wordedit import Ctx

GONE = (W + "del", W + "moveFrom")
PPR_ORDER = ("pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs "
             "suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd "
             "snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment "
             "textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange").split()
ALIGN = {"left": "left", "right": "right", "center": "center", "justify": "both"}
LAYOUT = {"align": "string", "left_cm": "number", "right_cm": "number", "first_line_cm": "number",
          "space_before_pt": "number", "space_after_pt": "number", "line_spacing": "number", "keep_with_next": "boolean",
          "page_break_before": "boolean"}


# =========================================================================== paragraph layout

def _child(ppr: Any, name: str, make: bool = True) -> Any:
    el = ppr.find(W + name)
    if el is None and make:
        el = _el("w:" + name)
        rank = PPR_ORDER.index(name)
        later = next((k for k in ppr if k.tag.split("}")[1] in PPR_ORDER and PPR_ORDER.index(k.tag.split("}")[1]) > rank), None)
        if later is not None:
            later.addprevious(el)
        else:
            ppr.append(el)
    return el


def _ppr(p: Any) -> Any:
    ppr = p.find(W + "pPr")
    if ppr is None:
        ppr = _el("w:pPr")
        p.insert(0, ppr)
    return ppr


def format_paragraph(ctx: Ctx, p: Any, style: Optional[str], layout: Optional[dict]) -> None:
    layout = layout or {}
    if not style and not layout:
        raise EditError("Give 'style' and/or 'layout'.")
    for k, v in layout.items():
        kind = LAYOUT.get(k)
        good = isinstance(v, bool) if kind == "boolean" else (isinstance(v, (int, float)) and not isinstance(v, bool)
                                                              if kind == "number" else v in ALIGN)
        if kind is None or not good:
            raise EditError("layout: %s=%r is not possible (use %s)." % (k, v, ", ".join(LAYOUT)))
        if kind == "number" and (abs(v) > 200 or (v < 0 and k not in ("first_line_cm", "left_cm", "right_cm"))
                                 or (k == "line_spacing" and v < 0.5)):
            raise EditError("layout: %s=%r is out of range." % (k, v))
    ppr = _ppr(p)
    before = deepcopy(ppr)
    if style:
        _child(ppr, "pStyle").set(W + "val", office._style_id(ctx.doc, style))
        # what was set by hand would hide the new style's own layout
        for name in ("numPr", "ind", "jc", "spacing", "outlineLvl"):
            if ppr.find(W + name) is not None:
                ppr.remove(ppr.find(W + name))
    if "align" in layout:
        _child(ppr, "jc").set(W + "val", ALIGN[layout["align"]])
    for key, name in (("left_cm", "left"), ("right_cm", "right")):
        if key in layout:
            ind = _child(ppr, "ind")
            twin = W + {"left": "start", "right": "end"}[name]
            if twin in ind.attrib:
                del ind.attrib[twin]
            ind.set(W + name, str(round(layout[key] * 567)))
    if "first_line_cm" in layout:
        ind, v = _child(ppr, "ind"), round(layout["first_line_cm"] * 567)
        for a in ("firstLine", "hanging", "firstLineChars", "hangingChars"):
            if W + a in ind.attrib:
                del ind.attrib[W + a]
        ind.set(W + ("firstLine" if v >= 0 else "hanging"), str(abs(v)))
    for key, name in (("space_before_pt", "before"), ("space_after_pt", "after")):
        if key in layout:
            sp = _child(ppr, "spacing")
            for a in (name + "Autospacing", name + "Lines"):
                if W + a in sp.attrib:
                    del sp.attrib[W + a]
            sp.set(W + name, str(round(layout[key] * 20)))
    if "line_spacing" in layout:
        sp = _child(ppr, "spacing")
        sp.set(W + "line", str(round(layout["line_spacing"] * 240)))
        sp.set(W + "lineRule", "auto")
    for key, name in (("keep_with_next", "keepNext"), ("page_break_before", "pageBreakBefore")):
        if key in layout:
            _child(ppr, name).set(W + "val", "1" if layout[key] else "0")
    if ctx.tracked and ppr.find(W + "pPrChange") is None:
        for name in ("rPr", "sectPr", "pPrChange"):
            for x in before.findall(W + name):
                before.remove(x)
        ch = ctx.rev.mark("w:pPrChange")
        ch.append(before)
        ppr.append(ch)


# =========================================================================== move, split and merge paragraphs

def _sect(p: Any) -> bool:
    return p.find(W + "pPr/" + W + "sectPr") is not None


def _open_ends(els: List[Any]) -> Optional[str]:
    """What starts inside these elements but ends outside (or the other way round)."""
    for name, words in (("commentRange", "a comment"), ("bookmark", "a bookmark (cross-reference target)"),
                        ("moveFromRange", "a tracked move"), ("moveToRange", "a tracked move")):
        ids = [{x.get(W + "id") for e in els for x in e.iter(W + name + end)} for end in ("Start", "End")]
        if ids[0] != ids[1]:
            return words
    kinds = [x.get(W + "fldCharType") for e in els for x in e.iter(W + "fldChar")]
    return "a field" if kinds.count("begin") != kinds.count("end") else None


def move_paragraphs(ctx: Ctx, p: Any, last: Any, target: Any, before: bool) -> int:
    group = [p]
    while group[-1] is not last:
        nxt = group[-1].getnext()
        if nxt is None:
            raise EditError("'through' must be a later paragraph in the same part of the document (not inside a table).")
        group.append(nxt)
    if target in group or any(g is a for a in target.iterancestors() for g in group):
        raise EditError("The new place is inside the moved paragraphs.")
    if target.getparent() is not p.getparent():
        raise EditError("Paragraphs can't be moved into or out of a table here.")
    if any(x.tag == W + "sectPr" for g in group for x in g.iter()):
        raise EditError("One of these paragraphs ends a section (page layout); move it in Word instead.")
    out = _open_ends(group)
    if out:
        raise EditError("%s reaches beyond the moved paragraphs. Move the neighbouring paragraphs along, or do it in Word."
                        % (out[0].upper() + out[1:]))
    n = sum(g.tag == W + "p" for g in group)
    where = target.addprevious if before else None
    if not ctx.tracked:
        if p.getparent().tag == W + "tc" and len(p.getparent().findall(W + "p")) == n:
            raise EditError("A table cell needs at least one paragraph.")
        if before:
            for g in group:
                where(g)
        else:
            for g in reversed(group):
                target.addnext(g)
        return n
    bad = [W + t for t in ("footnoteReference", "endnoteReference", "ins", "del", "moveFrom", "moveTo", "bookmarkStart",
                           "commentReference", "fldChar", "hyperlink", "tbl", "drawing", "pict", "rPrChange", "pPrChange")]
    if any(x.tag in bad for g in group for x in g.iter()):
        raise EditError("These paragraphs contain footnotes, fields, comments, bookmarks, tables or tracked changes, so the "
                        "move can't be recorded cleanly as a tracked change. Ask the user whether to move them with mode "
                        "'direct', in a call of its own.")
    group = [g for g in group if g.tag == W + "p"]
    copies = [deepcopy(g) for g in group]
    name = "move%d" % ctx.rev.next
    for els, tag in ((group, "moveFrom"), (copies, "moveTo")):
        start = ctx.rev.mark("w:%sRangeStart" % tag)
        start.set(W + "name", name)
        for el in els:
            _mark_paragraph(el, ctx.rev.mark("w:" + tag))
            runs = [r for r in el if r.tag == W + "r"]
            if runs:
                box = ctx.rev.mark("w:" + tag)
                runs[0].addprevious(box)
                box.extend(runs)
        els[0].find(W + "pPr").addnext(start)
    if before:
        for c in copies:
            target.addprevious(c)
    else:
        for c in reversed(copies):
            target.addnext(c)
    for els, tag in ((group, "moveFrom"), (copies, "moveTo")):
        start = els[0].find(W + tag + "RangeStart")
        els[-1].addnext(_el("w:%sRangeEnd" % tag, id=start.get(W + "id")))
    return n


def split_paragraph(ctx: Ctx, p: Any, after: str) -> None:
    how, el = wordedit.place_after(ctx, p, after)
    if how != "after":
        raise EditError("Choose words with text after them.")
    segs = ctx.segs(p)
    rest = [s for s in segs if any(el is k for k in s.els[0].itersiblings(preceding=True)) or False]
    if not rest:
        raise EditError("There is no text after these words, so there is nothing to split.")
    if rest[0].kind == "t" and rest[0].text[:1].isspace():
        pos = sum(wordedit._width(s) for s in segs[:segs.index(rest[0])])
        blank = len(rest[0].text) - len(rest[0].text.lstrip())
        if blank == len(rest[0].text) and len(rest) == 1:
            raise EditError("There is no text after these words, so there is nothing to split.")
        wordedit.replace_at(ctx, p, pos, pos + blank, "")
    first = _el("w:p")
    ppr = p.find(W + "pPr")
    if ppr is not None:
        copy = deepcopy(ppr)
        for name in ("sectPr", "rPr", "pPrChange", "pageBreakBefore"):
            for x in copy.findall(W + name):
                copy.remove(x)
        first.append(copy)
        if ppr.find(W + "pageBreakBefore") is not None:
            _child(copy, "pageBreakBefore").attrib.update(ppr.find(W + "pageBreakBefore").attrib)
            ppr.remove(ppr.find(W + "pageBreakBefore"))
    if el.getparent() is not p:
        raise EditError("This place is inside a field, link or tracked change. Choose words that end before or after it.")
    for k in [k for k in p if k is not ppr]:
        first.append(k)
        if k is el:
            break
    p.addprevious(first)
    if ctx.tracked:
        _mark_paragraph(first, ctx.rev.mark("w:ins"))


def merge_next(ctx: Ctx, p: Any) -> None:
    nxt = p.getnext()
    while nxt is not None and nxt.tag in (W + "bookmarkStart", W + "bookmarkEnd", W + "proofErr"):
        nxt = nxt.getnext()
    if nxt is None or nxt.tag != W + "p":
        raise EditError("No paragraph follows directly after this one (maybe a table or the end).")
    if _sect(p) or _sect(nxt):
        raise EditError("One of these paragraphs ends a section (page layout); merge them in Word instead.")
    if p.find(W + "pPr/" + W + "rPr/" + W + "del") is not None:
        raise EditError("This paragraph break is already marked as deleted (tracked change).")
    a, b = ctx.visible(p), ctx.visible(nxt)
    if a and b and not a[-1].isspace() and not b[0].isspace():
        texts = [s for s in ctx.segs(p) if s.kind == "t"]
        space = _el("w:r")
        if texts and texts[-1].els[0].find(W + "rPr") is not None:
            space.append(deepcopy(texts[-1].els[0].find(W + "rPr")))
            for x in space[0].findall(W + "rPrChange"):
                space[0].remove(x)
        t = _el("w:t")
        t.text = " "
        t.set(office.XML_SPACE, "preserve")
        space.append(t)
        if ctx.tracked:
            box = ctx.rev.mark("w:ins")
            box.append(space)
            space = box
        p.append(space)
    if ctx.tracked:
        _mark_paragraph(p, ctx.rev.mark("w:del"))
        return
    x = p.getnext()
    while x is not nxt:
        p.append(x)
        x = p.getnext()
    for k in [k for k in nxt if k.tag != W + "pPr"]:
        p.append(k)
    nxt.getparent().remove(nxt)


# =========================================================================== showing the formatting

OTHER = {"u": "underlined", "strike": "struck through", "smallCaps": "small caps", "highlight": "highlighted"}


def marked(ctx: Ctx, p: Any) -> Tuple[str, Dict[str, List[str]]]:
    """The paragraph with *italic* and **bold** as edit_word takes them, and the other formats with their words."""
    ps = p.find(W + "pPr/" + W + "pStyle")
    base = {}
    for t in ("i", "b"):
        el = ctx._style_value(ps.get(W + "val"), t) if ps is not None else None
        base[t] = el is not None and el.get(W + "val") not in ("0", "false", "off")
    pieces: List[List[str]] = []
    other: Dict[str, List[str]] = {}
    last: Dict[str, bool] = {}
    for r in p.iter(W + "r"):
        if wordedit._in(r, GONE):
            continue
        text = office._para_text(r, ctx.labels)
        if not text:
            continue
        mark = r.find(W + "footnoteReference") is not None or r.find(W + "endnoteReference") is not None
        flags = "" if mark else "".join(t for t in "ib" if ctx.value(r, t) and not base[t])
        if mark and pieces:
            flags = pieces[-1][0]
        shown = text.replace("*", "\\*")
        if pieces and pieces[-1][0] == flags:
            pieces[-1][1] += shown
        else:
            pieces.append([flags, shown])
        for t, name in {**OTHER, "vertAlign": ""}.items():
            v = "" if mark else ctx.value(r, t)
            name = name or v
            if v and text.strip():
                if last.get(t):
                    other[name][-1] += text
                else:
                    other.setdefault(name, []).append(text)
            last[t] = bool(v) and name in other
    out = []
    for flags, text in pieces:
        star = {"": "", "i": "*", "b": "**", "ib": "***"}[flags]
        core = text.strip()
        if not star or not core:
            out.append(text)
            continue
        lead = text[:len(text) - len(text.lstrip())]
        out.append(lead + star + core + star + text[len(lead) + len(core):])
    return "".join(out), other


def layout_of(p: Any) -> List[str]:
    """What is set on the paragraph itself (not by its style)."""
    ppr = p.find(W + "pPr")
    if ppr is None:
        return []
    out = []
    get = lambda name, a: (ppr.find(W + name).get(W + a) or "") if ppr.find(W + name) is not None else ""  # noqa: E731
    num = lambda x: x.lstrip("-").isdigit()  # noqa: E731
    if get("jc", "val"):
        out.append({"both": "justified", "center": "centered"}.get(get("jc", "val"), get("jc", "val")))
    for a, words in (("left", "left indent"), ("right", "right indent"), ("firstLine", "first line"), ("hanging", "hanging")):
        v = get("ind", a)
        if num(v) and int(v):
            out.append("%s %.2g cm" % (words, int(v) / 567))
    for a, words in (("before", "space before"), ("after", "space after")):
        if num(get("spacing", a)):
            out.append("%s %g pt" % (words, int(get("spacing", a)) / 20))
    if num(get("spacing", "line")) and get("spacing", "lineRule") in ("", "auto"):
        out.append("line spacing %.3g" % (int(get("spacing", "line")) / 240))
    if ppr.find(W + "numPr") is not None:
        out.append("list")
    return out


def describe(other: Dict[str, List[str]]) -> List[str]:
    return ["%s: %s" % (k, ", ".join("«%s»" % x.strip()[:60] for x in v[:6]) + (" …" if len(v) > 6 else ""))
            for k, v in other.items()]


# =========================================================================== comparing

_WORDS = re.compile(r"\w+|\s+|[^\w\s]")
_ANY_MARK = re.compile(r"\[\^[^\]]+\]")


def _inline(old: str, new: str) -> str:
    """The changed places of one paragraph: …before [-old-]{+new+} after…"""
    a, b = _WORDS.findall(old), _WORDS.findall(new)
    ops = SequenceMatcher(None, a, b, autojunk=False).get_opcodes()
    joined: List[List[str]] = []                # [kind, old, new]
    for tag, i, j, k, m in ops:
        x, y = "".join(a[i:j]), "".join(b[k:m])
        if joined and (tag != "equal" or not x.strip()) and joined[-1][0] == "c":
            joined[-1][1] += x
            joined[-1][2] += y
        else:
            joined.append(["=" if tag == "equal" else "c", x, y])
    out = []
    for n, (kind, x, y) in enumerate(joined):
        if kind == "c":
            out.append(("[-%s-]" % x if x else "") + ("{+%s+}" % y if y else ""))
        elif len(x) > 90:
            out.append((x[:40] if n else "") + "…" + (x[-40:] if n < len(joined) - 1 else ""))
        else:
            out.append(x)
    return "".join(out)


def _match(old: List[str], new: List[str]) -> List[Tuple[Optional[int], Optional[int]]]:
    """Pairs of old and new positions that are not equal; None = only on the other side."""
    out: List[Tuple[Optional[int], Optional[int]]] = []
    for tag, i, j, k, m in SequenceMatcher(None, old, new, autojunk=False).get_opcodes():
        if tag == "equal":
            continue
        at = k
        for x in range(i, j):
            best, score = None, 0.5
            for y in range(at, min(m, at + 40)):
                s = SequenceMatcher(None, _WORDS.findall(old[x]), _WORDS.findall(new[y]), autojunk=False)
                if s.quick_ratio() > score and s.ratio() > score:
                    best, score = y, s.ratio()
            if best is None:
                out.append((x, None))
                continue
            out.extend((None, y) for y in range(at, best))
            out.append((x, best))
            at = best + 1
        out.extend((None, y) for y in range(at, m))
    return out


def compare(old: bytes, new: bytes, start: int = 1) -> Dict[str, Any]:
    sides = []
    for data in (old, new):
        ctx = Ctx(office._open_docx(data), "direct", "")
        body = [(("¶%d" % i), office._para_text(p, ctx.labels), marked(ctx, p),
                 ", ".join([office._style_name(ctx.doc, p) or "Normal"] + layout_of(p)))
                for i, p in enumerate(ctx.paras)]
        notes = [("footnote %d" % n, wordedit.note_text(f), None, "") for n, f, gone in wordedit.notes_in_order(ctx.doc)
                 if not gone]
        rich = {n: [marked(ctx, p) for p in f.iter(W + "p")] for n, f, _ in wordedit.notes_in_order(ctx.doc)}
        notes = [(w, t, rich[int(w.split()[1])], s) for w, t, _, s in notes]
        sides.append((body, notes))
    found: List[Dict[str, str]] = []
    for part in (0, 1):
        a, b = sides[0][part], sides[1][part]
        ta, tb = [_ANY_MARK.sub("[^]", x[1]) for x in a], [_ANY_MARK.sub("[^]", x[1]) for x in b]
        if not part:
            keep = [[i for i, t in enumerate(ts) if t.strip()] for ts in (ta, tb)]
            a, b = [a[i] for i in keep[0]], [b[i] for i in keep[1]]
            ta, tb = [ta[i] for i in keep[0]], [tb[i] for i in keep[1]]
        for x, y in _match(ta, tb):
            if x is None:
                found.append({"where": b[y][0], "type": "new", "text": b[y][1]})
            elif y is None:
                found.append({"where": "%s (old)" % a[x][0], "type": "removed", "text": a[x][1]})
            else:
                found.append({"where": b[y][0] + ("" if a[x][0] == b[y][0] else " (old: %s)" % a[x][0]), "type": "changed",
                              "text": _inline(ta[x], tb[y])})
        for tag, i, j, k, _ in SequenceMatcher(None, ta, tb, autojunk=False).get_opcodes():
            for d in range(j - i) if tag == "equal" else ():
                p, q = a[i + d], b[k + d]
                clean = lambda v: _ANY_MARK.sub("[^]", str(v))  # noqa: E731
                if clean(p[2]) != clean(q[2]) or p[3] != q[3]:
                    text = _inline(_ANY_MARK.sub("[^]", p[2][0]), _ANY_MARK.sub("[^]", q[2][0])) if not part \
                        and clean(p[2][0]) != clean(q[2][0]) else ""
                    found.append({"where": q[0], "type": "formatting", "text": text or (
                        "paragraph: %s -> %s" % (p[3], q[3]) if p[3] != q[3] else "other formatting")})
    if not found:
        return {"differences": 0, "note": "The text, footnotes and formatting (characters, styles, alignment, indents, spacing) are the same."}
    if not 1 <= start <= len(found):
        raise EditError("start must be between 1 and %d." % len(found))
    shown, cut = office._clip([x["where"] + x["type"] + x["text"] for x in found[start - 1:]])
    res: Dict[str, Any] = {"differences": len(found), "list": found[start - 1:start - 1 + len(shown)],
                           "legend": "[-old-]{+new+}; [^] is a footnote mark; footnotes that only shifted are not listed"}
    if cut:
        res["more"] = "Continue with start=%d." % (start + len(shown))
    return res


# =========================================================================== references to earlier footnotes

_UP = "A-ZÄÖÜÀÂÇÉÈÊËÎÏÔÙÛŒ"
_ONE = r"(?:(?:von|van|de|du|della|di|la|le|der|den|zu)\s+)*[%s][\w’'\-]+" % _UP
_GROUP = r"%s(?:\s*/\s*%s)*" % (_ONE, _ONE)
_BY = re.compile(r"(%s)?,?\s*\(((?:oben|vorn|hiervor|siehe|zit\.(?: in)?|supra)\s+)?(?:Anm\.?|Fn\.?|FN|Fussn\.?|Fußn\.?|note|n\.)"
                 r"\s*(\d+)\)" % _GROUP)
_AAO = re.compile(r"(?:(%s)\s*,?\s*)?\(?\ba\.\s*a\.\s*O\b\.?\)?" % _GROUP)
_SAME = re.compile(r"^\W*(?:(?:vgl|siehe|s)\.?\s+)?(?:ebenda|ebd\.?|ibid(?:em)?\.?)", re.I)
_YEAR = re.compile(r"(?<!\d)(?:1[5-9]|20)\d\d(?!\d)")


def _surnames(group: str) -> List[str]:
    return [x.strip().split()[-1] for x in group.split("/")]


def _has(text: str, name: str) -> Optional[int]:
    m = re.search(r"(?<!\w)%s(?!\w)" % re.escape(name), text)
    return m.end() if m else None


def _in_full(text: str, names: List[str]) -> str:
    """'yes', 'maybe' (named, but no year follows), 'short' (only as '(Anm. n)' or 'a. a. O.') or ''."""
    rest = _AAO.sub(" ", _BY.sub(" ", text))
    if all(_has(rest, n) is not None for n in names):
        ends = [_has(rest, n) or 0 for n in names]
        return "yes" if _YEAR.search(rest[max(ends):max(ends) + 500]) else "maybe"
    return "short" if all(_has(text, n) is not None for n in names) else ""


def check_references(data: bytes) -> Dict[str, Any]:
    doc = office._open_docx(data)
    labels = wordedit.labels(doc)
    notes = {n: " ".join(office._para_text(p, labels) for p in f.iter(W + "p")) for n, f, gone in wordedit.notes_in_order(doc)
             if not gone}
    units = [("footnote %d" % n, n, t) for n, t in notes.items()] + \
        [("¶%d" % i, 0, office._para_text(p, labels)) for i, p in enumerate(office._word_paragraphs(doc))]
    wrong: List[dict] = []
    look: List[dict] = []
    unnamed: List[str] = []
    ok = 0

    def tip(names: List[str], own: int) -> str:
        full = [n for n, t in notes.items() if _in_full(t, names) == "yes" and (not own or n <= own)]
        return "Cited in full in footnote %s." % ", ".join(map(str, full[:4])) if full else \
            "No footnote%s cites this in full." % (" up to here" if own else "")

    for where, own, text in units:
        for m in _BY.finditer(text):
            group, n = m.group(1), int(m.group(3))
            shown = m.group(0).strip(" ,")
            entry = {"where": where, "reference": shown}
            if not group:
                if n not in notes:
                    wrong.append({**entry, "problem": "There is no footnote %d." % n})
                else:
                    unnamed.append("%s: …%s" % (where, text[max(0, m.start() - 30):m.end()].strip()))
                continue
            names = _surnames(group)
            if n not in notes:
                wrong.append({**entry, "problem": "There is no footnote %d." % n, "hint": tip(names, own)})
            elif own and n >= own:
                wrong.append({**entry, "problem": "Points to %s." % ("itself" if n == own else "a later footnote"),
                              "hint": tip(names, own)})
            else:
                state = _in_full(notes[n], names)
                if state == "yes":
                    ok += 1
                elif state == "maybe":
                    look.append({**entry, "problem": "Footnote %d names %s, but without a year after it; maybe not the full "
                                                     "citation." % (n, group)})
                elif state == "short":
                    wrong.append({**entry, "problem": "Footnote %d has it only as a short reference itself." % n,
                                  "hint": tip(names, own)})
                else:
                    missing = [x for x in names if _has(notes[n], x) is None]
                    before = re.search(r"([%s][\w\-]+)\s+$" % _UP, text[:m.start()])
                    person = re.fullmatch(r"[%s][a-zà-ÿ’'\-]+.*" % _UP, names[0]) is not None
                    if (before and _has(notes[n], before.group(1)) is not None) or not person:
                        look.append({**entry, "problem": "Probably an abbreviation: %s is not written like this in footnote %d."
                                                         % (group, n)})
                    else:
                        wrong.append({**entry, "problem": "Footnote %d does not contain %s." % (n, ", ".join(missing)),
                                      "hint": tip(names, own)})
        for m in _AAO.finditer(text) if own else ():
            entry = {"where": where, "reference": m.group(0).strip(" ,(")}
            before = text[:m.start()]
            near = before + " " + notes.get(own - 1, "")
            if m.group(1) and all(_has(near, x) is not None for x in _surnames(m.group(1))):
                ok += 1
            elif m.group(1):
                wrong.append({**entry, "problem": "Neither this footnote before it nor footnote %d names %s."
                                                  % (own - 1, m.group(1)), "hint": tip(_surnames(m.group(1)), own)})
            elif before.strip(" .,;") or own - 1 in notes:
                unnamed.append("%s: %s" % (where, entry["reference"]))
        if own and _SAME.match(text):
            prev = notes.get(own - 1, "")
            if ";" in prev or not prev:
                look.append({"where": where, "reference": _SAME.match(text).group(0).strip(),
                             "problem": "The footnote before it cites several works." if prev else "No footnote comes before it."})
            else:
                ok += 1
    res: Dict[str, Any] = {"checked": ok + len(wrong) + len(look), "correct": ok}
    for key, xs in (("wrong", wrong), ("please_check", look), ("without_a_name", unnamed)):
        if xs:
            res[key] = xs[:100]
            if len(xs) > 100:
                res["more_" + key] = len(xs) - 100
    res["note"] = ("Nothing was changed. Checked: 'Name (Anm. n)' and 'a. a. O.' against the footnote's text, by names and years; "
                   "whether title and page are right is not checked. References like 'S. 241 Fn. 6' (footnotes in other works) "
                   "are left out.")
    return res
