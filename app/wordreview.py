"""Reviewing Word documents: read, accept and reject tracked changes; read, add, answer, resolve and delete
comments; find and replace in the whole document. Footnotes are included everywhere.

Tracked changes have no number in Word. Here they are numbered in reading order (text first, then footnotes);
the numbers are valid for one version of the file.
"""

from __future__ import annotations

import hashlib
import json
import random
from copy import deepcopy
from typing import Any, Dict, Iterator, List, Optional, Tuple

import office
import wordedit
from office import W, EditError, _el
from wordedit import Ctx

W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
W15 = "{http://schemas.microsoft.com/office/word/2012/wordml}"
REL_EXT = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"
CT_EXT = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"
BETWEEN = tuple(W + t for t in ("bookmarkStart", "bookmarkEnd", "proofErr", "moveFromRangeStart", "moveFromRangeEnd",
                                "moveToRangeStart", "moveToRangeEnd", "commentRangeStart", "commentRangeEnd"))
FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
RUN_CHANGES = tuple(W + t for t in ("ins", "del", "moveFrom", "moveTo"))
COMES, GOES = (W + "ins", W + "moveTo"), (W + "del", W + "moveFrom")
LAYOUT = tuple(W + t for t in ("sectPrChange", "tblPrChange", "tblGridChange", "trPrChange", "tcPrChange", "tblPrExChange",
                               "numberingChange"))
FORMAT_NAMES = {"i": "italic", "b": "bold", "u": "underline", "strike": "strikethrough", "smallCaps": "small caps",
                "vertAlign": "super-/subscript", "highlight": "highlight", "color": "colour", "sz": "size",
                "rFonts": "font", "rStyle": "character style", "pStyle": "paragraph style", "jc": "alignment",
                "ind": "indent", "spacing": "spacing", "numPr": "numbering"}


# =========================================================================== tracked changes: reading

class Change:
    def __init__(self, where: str, kind: str, el: Any):
        self.where, self.kind, self.els = where, kind, [el]
        self.author, self.date = el.get(W + "author") or "", (el.get(W + "date") or "")[:16]
        self.old, self.new, self.note = "", "", ""
        self.whole_paragraph = False

    def as_dict(self, n: int) -> dict:
        d: Dict[str, Any] = {"id": n, "where": self.where, "type": self.kind, "author": self.author, "date": self.date}
        if self.old:
            d["old"] = _short(self.old)
        if self.new:
            d["new"] = _short(self.new)
        if self.note:
            d["what"] = self.note
        return d


def _short(s: str, n: int = 600) -> str:
    return s if len(s) <= n else s[:n // 2] + " […] " + s[-n // 2:]


def _text(el: Any, ctx: Ctx) -> str:
    """Text of an inserted or deleted piece; what is deleted again inside an insertion is left out."""
    out = []
    for x in el.iter():
        if x.tag in (W + "t", W + "delText"):
            if x.tag == W + "delText" and el.tag in COMES:
                continue
            out.append(x.text or "")
        elif x.tag == W + "tab":
            out.append("\t")
        elif x.tag in (W + "br", W + "cr"):
            out.append("\n")
        elif x.tag == W + "footnoteReference":
            out.append("[^%s]" % ctx.labels.get(("footnote", x.get(W + "id")), "*"))
    return "".join(out)


def _stories(ctx: Ctx) -> Iterator[Tuple[str, str, Any]]:
    """(place, w:id of the footnote or '', paragraph) for the text and then the footnotes."""
    numbers = {id(p): i for i, p in enumerate(ctx.paras)}
    for p in ctx.doc.element.body.iter(W + "p"):
        if wordedit._in(p, (FALLBACK,)):
            continue
        yield ("¶%d" % numbers[id(p)] if id(p) in numbers else "text box"), "", p
    if ctx.root is not None:
        notes = {f.get(W + "id"): f for f in ctx.root.iter(W + "footnote")}
        for n, r in enumerate(ctx.refs, 1):
            for p in (notes[r.get(W + "id")].iter(W + "p") if r.get(W + "id") in notes else ()):
                yield "footnote %d" % n, r.get(W + "id"), p


def _owner(el: Any) -> Any:
    while el is not None and el.tag != W + "p":
        el = el.getparent()
    return el


def _touching(a: Any, b: Any) -> bool:
    if a.getparent() is not b.getparent():
        return False
    x = a.getnext()
    while x is not None and x is not b:
        if x.tag not in wordedit.IGNORED:
            return False
        x = x.getnext()
    return x is b


def _format_diff(change: Any) -> str:
    new, old = change.getparent(), change[0] if len(change) else None
    kids = lambda e: {k.tag: sorted(k.attrib.items()) for k in e if k.tag != change.tag} if e is not None else {}  # noqa: E731
    a, b = kids(old), kids(new)
    name = lambda t: FORMAT_NAMES.get(t.split("}")[1], "")  # noqa: E731
    parts = []
    for t in list(b) + [t for t in a if t not in b]:
        if a.get(t) == b.get(t) or not name(t):
            continue
        val = next((v for _, v in b.get(t, []) if not v.isspace()), "") if t in b else ""
        parts.append(name(t) + (" removed" if t not in b or val in ("0", "none", "false") else
                                (": " + val if val and val not in ("1", "single", "true") else " set")))
    return ", ".join(parts) or "formatting"


def changes(ctx: Ctx) -> List[Change]:
    body: List[Change] = []
    in_notes: Dict[str, List[Change]] = {}
    moves: Dict[str, Change] = {}
    names: Dict[Any, str] = {}
    for root in [ctx.doc.element.body] + ([ctx.root] if ctx.root is not None else []):
        open_: Dict[str, str] = {}
        for x in root.iter(*[W + t for t in ("moveFromRangeStart", "moveToRangeStart", "moveFromRangeEnd", "moveToRangeEnd",
                                             "moveFrom", "moveTo")]):
            if x.tag.endswith("RangeStart"):
                open_[x.get(W + "id")] = x.get(W + "name") or x.get(W + "id")
            elif x.tag.endswith("RangeEnd"):
                open_.pop(x.get(W + "id"), None)
            elif open_:
                names[x] = list(open_.values())[-1]
    for where, nid, p in _stories(ctx):
        out = in_notes.setdefault(nid, []) if nid else body
        last: Optional[Change] = None
        for el in p.iter(*RUN_CHANGES, W + "rPrChange"):
            if _owner(el) is not p or wordedit._in(el, (FALLBACK,)):
                continue
            par = el.getparent()
            if el.tag == W + "rPrChange":
                run = par.getparent()
                if run is None or run.tag != W + "r":
                    if run is not None and run.tag == W + "pPr":
                        c = Change(where, "format", el)
                        c.note = "paragraph mark: " + _format_diff(el)
                        out.append(c)
                    continue
                what, txt = _format_diff(el), _text(run, ctx)
                if last is not None and last.kind == "format" and last.note == what and last.author == (el.get(W + "author") or "") \
                        and last.date == (el.get(W + "date") or "")[:16] and _touching(last.els[-1].getparent().getparent(), run):
                    last.els.append(el)
                    last.new += txt
                    continue
                last = Change(where, "format", el)
                last.note, last.new = what, txt
                out.append(last)
                continue
            if par.tag == W + "rPr":
                continue                                    # the paragraph mark: below
            txt = _text(el, ctx)
            if el.tag in (W + "moveFrom", W + "moveTo"):
                key = names.get(el, "")
                c = moves.get(key) if key else None
                if c is None:
                    c = Change(where, "move", el)
                    out.append(c)
                    if key:
                        moves[key] = c
                else:
                    c.els.append(el)
                    if el.tag == W + "moveTo" and "to " not in c.note:
                        c.note = "from %s to %s" % (c.where, where)
                    elif el.tag == W + "moveFrom" and "from " not in c.note and c.els[0].tag == W + "moveTo":
                        c.note = "from %s to %s" % (where, c.where)
                if el.tag == W + "moveTo":
                    c.new += txt
                else:
                    c.old += txt
                last = None
                continue
            if last is not None and last.kind in ("insert", "delete", "replace") and last.author == (el.get(W + "author") or "") \
                    and last.date == (el.get(W + "date") or "")[:16] and _touching(last.els[-1], el):
                last.els.append(el)
            else:
                last = Change(where, "", el)
                out.append(last)
            if el.tag == W + "ins":
                last.new += txt
            else:
                last.old += txt
            tags = {x.tag for x in last.els}
            last.kind = "replace" if len(tags) > 1 else ("insert" if el.tag == W + "ins" else "delete")
        ppr = p.find(W + "pPr")
        if ppr is None:
            continue
        for el in ppr.findall(W + "pPrChange"):
            c = Change(where, "format", el)
            c.note = "paragraph: " + _format_diff(el)
            out.append(c)
        for el in (ppr.find(W + "rPr") if ppr.find(W + "rPr") is not None else []):
            if el.tag not in RUN_CHANGES:
                continue
            move = next((names[x] for x in [el, *p.iter(el.tag)] if names.get(x) in moves), None) \
                if el.tag in (W + "moveFrom", W + "moveTo") else None
            if move is not None:
                moves[move].els.append(el)
                continue
            kind = "insert" if el.tag in COMES else "delete"
            content = [k for k in p if k.tag not in wordedit.IGNORED]
            if last is not None and last.kind == kind and last.author == (el.get(W + "author") or "") and content \
                    and last.els[-1] is content[-1]:
                last.els.append(el)
                last.whole_paragraph = last.els[0] is content[0]
                last.note = "whole paragraph" if last.whole_paragraph else "including the paragraph break"
            else:
                c = Change(where, kind, el)
                c.note = "empty paragraph" if not content else "paragraph break after this paragraph"
                out.append(c)
    for el in ctx.doc.element.body.iter(*LAYOUT, W + "ins", W + "del", W + "cellIns", W + "cellDel", W + "cellMerge"):
        row = el.getparent().tag == W + "trPr"
        if el.tag in (W + "ins", W + "del") and not row:
            continue
        c = Change("table" if "sect" not in el.tag else "page layout", "table row" if row else "layout", el)
        c.note = ("row inserted" if el.tag == W + "ins" else "row deleted") if row else el.tag.split("}")[1]
        body.append(c)
    # the text of an inserted or deleted footnote belongs to the change of its mark
    for c in body:
        for el in list(c.els):
            if el.getparent().tag == W + "rPr":
                continue
            for r in el.iter(W + "footnoteReference"):
                for k in list(in_notes.get(r.get(W + "id"), [])):
                    if k.author == c.author and all(x.tag == el.tag for x in k.els):
                        c.els.extend(k.els)
                        c.note = (c.note + "; " if c.note else "") + "with footnote %s: %s" % (
                            ctx.labels.get(("footnote", r.get(W + "id")), "?"), _short((k.new or k.old).strip(), 200))
                        in_notes[r.get(W + "id")].remove(k)
    out = list(body)
    for r in ctx.refs:
        out.extend(in_notes.pop(r.get(W + "id"), []))
    return out


# =========================================================================== tracked changes: accept and reject

def _unwrap(el: Any) -> None:
    for t in list(el.iter(W + "delText")):
        if not wordedit._in(t, (W + "del",)) or _nearest_del(t) is el:
            t.tag = W + "t"
    for t in list(el.iter(W + "delInstrText")):
        if _nearest_del(t) is el or _nearest_del(t) is None:
            t.tag = W + "instrText"
    for k in list(el):
        el.addprevious(k)
    el.getparent().remove(el)


def _nearest_del(el: Any) -> Any:
    el = el.getparent()
    while el is not None and el.tag != W + "del":
        el = el.getparent()
    return el


def _join_next(p: Any) -> None:
    """Remove the paragraph break after p."""
    content = [k for k in p if k.tag != W + "pPr" and k.tag not in (W + "proofErr",)]
    ppr = p.find(W + "pPr")
    if ppr is not None and ppr.find(W + "sectPr") is not None:
        return
    nxt = p.getnext()
    while nxt is not None and nxt.tag in BETWEEN:
        nxt = nxt.getnext()
    if nxt is None or nxt.tag != W + "p":
        alone = p.getparent().tag == W + "tc" and len(p.getparent().findall(W + "p")) == 1
        if not content and not alone and (nxt is None or nxt.tag != W + "tbl") and p.getprevious() is not None \
                and p.getprevious().tag == W + "p":
            p.getparent().remove(p)
        return
    keep_first = not any(k.tag not in wordedit.IGNORED for k in nxt)
    npr = nxt.find(W + "pPr")
    if keep_first and content and ppr is not None and (npr is None or npr.find(W + "sectPr") is None):
        if npr is not None:
            nxt.remove(npr)
        npr = ppr
        nxt.insert(0, ppr)
    at = 1 if npr is not None else 0
    for k in reversed(content):
        nxt.insert(at, k)
    p.getparent().remove(p)


def _settle(ctx: Ctx, c: Change, accept: bool) -> None:
    joins = []
    for el in c.els:
        par = el.getparent()
        if par is None:
            continue                # went away together with an enclosing change
        if el.tag in RUN_CHANGES:
            stays = (el.tag in COMES) == accept
            if par.tag == W + "rPr":
                p = _owner(par)
                par.remove(el)
                if not stays:
                    joins.append(p)
            elif par.tag == W + "trPr":
                row = par.getparent()
                if stays:
                    par.remove(el)
                else:
                    row.getparent().remove(row)
            elif stays:
                _unwrap(el)
            else:
                par.remove(el)
                if par.tag in RUN_CHANGES and not len(par) and par.getparent() is not None:
                    par.getparent().remove(par)
        elif el.tag in (W + "cellIns", W + "cellDel", W + "cellMerge", W + "numberingChange", W + "tblGridChange"):
            raise EditError("Change %s (%s) can only be accepted or rejected in Word." % (c.where, el.tag.split("}")[1]))
        elif accept:
            par.remove(el)
        else:
            old = el[0] if len(el) else None
            keep = [k for k in par if k.tag in (W + "rPr", W + "sectPr", W + "headerReference", W + "footerReference")] \
                if el.tag in (W + "pPrChange", W + "sectPrChange") else \
                [k for k in par if k.tag in RUN_CHANGES]
            for k in list(par):
                par.remove(k)
            for k in (list(old) if old is not None else []):
                par.append(k)
            heads = [k for k in keep if k.tag.endswith("Reference") or k.tag in RUN_CHANGES]
            for i, k in enumerate(heads):
                par.insert(i, k)
            par.extend([k for k in keep if k not in heads])
    for p in joins:
        if p.getparent() is not None:
            _join_next(p)


def _clean_up(ctx: Ctx, notes_before: set, comments_before: set) -> None:
    left = {r.get(W + "id") for r in ctx.doc.element.body.iter(W + "footnoteReference")}
    if ctx.root is not None:
        for f in list(ctx.root.iter(W + "footnote")):
            if f.get(W + "id") in notes_before - left:
                f.getparent().remove(f)
    roots = [ctx.doc.element.body] + ([ctx.root] if ctx.root is not None else [])
    if not any(True for r in roots for _ in r.iter(W + "moveFrom", W + "moveTo")):
        for r in roots:
            for x in list(r.iter(*[W + t for t in ("moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart",
                                                   "moveToRangeEnd")])):
                x.getparent().remove(x)
    gone = comments_before - {r.get(W + "id") for x in roots for r in x.iter(W + "commentReference")}
    if gone:
        store = Comments(ctx)
        for cid in gone:
            store.remove(cid)
        store.write()


def _comment_refs(ctx: Ctx) -> set:
    roots = [ctx.doc.element.body] + ([ctx.root] if ctx.root is not None else [])
    return {r.get(W + "id") for x in roots for r in x.iter(W + "commentReference")}


def review(data: bytes, action: str, ids: Optional[List[int]] = None, everything: bool = False, author: Optional[str] = None,
           info: Optional[dict] = None) -> Tuple[bytes, List[str]]:
    if action not in ("accept", "reject"):
        raise EditError("action must be 'accept' or 'reject'.")
    if bool(ids) == bool(everything):
        raise EditError("Give either 'changes' (the ids from read_file) or all=true.")
    ctx = Ctx(office._open_docx(data), "direct", "")
    found = changes(ctx)
    if not found:
        raise EditError("This document has no tracked changes.")
    before = wordedit._visible(ctx.refs)
    if everything:
        picked = [(n, c) for n, c in enumerate(found, 1) if not author or c.author.lower() == author.strip().lower()]
        if not picked:
            raise EditError("No tracked changes by %r. Authors: %s." % (author, ", ".join(sorted({c.author for c in found}))))
    else:
        for i in ids or []:
            if not isinstance(i, int) or isinstance(i, bool) or not 1 <= i <= len(found):
                raise EditError("Change %r does not exist (1-%d). Nothing was saved." % (i, len(found)))
        picked = [(n, c) for n, c in enumerate(found, 1) if n in set(ids or [])]
        if author and any(c.author.lower() != author.strip().lower() for _, c in picked):
            raise EditError("Not all of these changes are by %r. Nothing was saved." % author)
    notes_before = {r.get(W + "id") for r in ctx.doc.element.body.iter(W + "footnoteReference")}
    comments_before = _comment_refs(ctx)
    done = []
    for n, c in picked:
        _settle(ctx, c, action == "accept")
        done.append("%s: %sed change %d (%s by %s%s)" % (c.where, action, n, c.kind, c.author, "".join(
            ", %s %r" % (k, v[:80]) for k, v in (("old", c.old), ("new", c.new)) if v)))
    _clean_up(ctx, notes_before, comments_before)
    ctx.notes_changed = ctx.root is not None
    if info is not None:
        stale = wordedit._stale_references(ctx, before, wordedit._visible(wordedit.note_refs(ctx.doc)))
        if stale:
            info["check_references"] = stale
        info["changes_left"] = len(found) - len(picked)
    return wordedit.finish(ctx), done


# =========================================================================== comments

class Comments:
    """comments.xml with its companions (threads, resolved state, ids)."""

    def __init__(self, ctx: Ctx):
        from docx.oxml.parser import parse_xml
        self.ctx = ctx
        self.main = None
        self.side: Dict[str, Tuple[Any, Any]] = {}
        for rel in ctx.doc.part.rels.values():
            kind = rel.reltype.rsplit("/", 1)[-1]
            if rel.is_external:
                continue
            if kind == "comments":
                self.main = rel.target_part.element
            elif kind in ("commentsExtended", "commentsIds", "commentsExtensible"):
                self.side[kind] = (rel.target_part, parse_xml(rel.target_part.blob))

    def all(self) -> List[Any]:
        return list(self.main.iter(W + "comment")) if self.main is not None else []

    def get(self, cid: Any) -> Any:
        for c in self.all():
            if c.get(W + "id") == str(cid):
                return c
        raise EditError("Comment %r does not exist. Use the ids from read_file." % cid)

    @staticmethod
    def para_id(c: Any, make: bool = False) -> str:
        ps = list(c.iter(W + "p"))
        if not ps:
            return ""
        pid = ps[-1].get(W14 + "paraId") or ""
        if not pid and make:
            pid = "%08X" % random.randint(1, 0x7FFFFFFE)
            ps[-1].set(W14 + "paraId", pid)
        return pid

    def ex(self, c: Any, make: bool = False) -> Any:
        pid = self.para_id(c, make)
        if "commentsExtended" not in self.side:
            if not make:
                return None
            from docx.opc.packuri import PackURI
            from docx.opc.part import Part
            from docx.oxml.parser import parse_xml
            xml = b'<w15:commentsEx xmlns:w15="%s"/>' % W15.strip("{}").encode()
            part = Part(PackURI("/word/commentsExtended.xml"), CT_EXT, xml, self.ctx.doc.part.package)
            self.ctx.doc.part.relate_to(part, REL_EXT)
            self.side["commentsExtended"] = (part, parse_xml(xml))
        root = self.side["commentsExtended"][1]
        for x in root:
            if pid and (x.get(W15 + "paraId") or "").upper() == pid.upper():
                return x
        if not make:
            return None
        x = root.makeelement(W15 + "commentEx", {W15 + "paraId": pid, W15 + "done": "0"})
        root.append(x)
        return x

    def parent(self, c: Any) -> Any:
        x = self.ex(c)
        up = (x.get(W15 + "paraIdParent") or "").upper() if x is not None else ""
        return next((k for k in self.all() if up and self.para_id(k).upper() == up), None)

    def resolved(self, c: Any) -> bool:
        x = self.ex(c)
        return x is not None and x.get(W15 + "done") in ("1", "true")

    def anchors(self, cid: str) -> List[Any]:
        roots = [self.ctx.doc.element.body] + ([self.ctx.root] if self.ctx.root is not None else [])
        return [x for r in roots for x in r.iter(W + "commentRangeStart", W + "commentRangeEnd", W + "commentReference")
                if x.get(W + "id") == cid]

    def remove(self, cid: str) -> None:
        for x in self.anchors(cid):
            if x.tag == W + "commentReference":
                run = x.getparent()
                run.remove(x)
                if not [k for k in run if k.tag != W + "rPr"] and run.getparent() is not None:
                    run.getparent().remove(run)
            else:
                x.getparent().remove(x)
        for c in self.all():
            if c.get(W + "id") != cid:
                continue
            pid = self.para_id(c).upper()
            durable = ""
            for kind in ("commentsExtended", "commentsIds", "commentsExtensible"):
                for x in list(self.side[kind][1]) if kind in self.side else []:
                    attrs = {k.split("}")[1]: v for k, v in x.attrib.items()}
                    if (pid and attrs.get("paraId", "").upper() == pid) or \
                            (kind == "commentsExtensible" and durable and attrs.get("durableId", "").upper() == durable):
                        durable = attrs.get("durableId", "").upper() or durable
                        x.getparent().remove(x)
            c.getparent().remove(c)

    def write(self) -> None:
        from lxml import etree
        for part, root in self.side.values():
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _comment_places(ctx: Ctx) -> Dict[str, Tuple[str, str]]:
    """comment id -> (place, the text it is attached to)"""
    where: Dict[str, str] = {}
    text: Dict[str, List[str]] = {}
    open_: List[str] = []
    for place, _, p in _stories(ctx):
        for x in p.iter():
            if x.tag == W + "commentRangeStart":
                open_.append(x.get(W + "id"))
                where.setdefault(x.get(W + "id"), place)
                text[x.get(W + "id")] = []
            elif x.tag == W + "commentRangeEnd":
                if x.get(W + "id") in open_:
                    open_.remove(x.get(W + "id"))
            elif x.tag == W + "commentReference":
                where.setdefault(x.get(W + "id"), place)
            elif open_ and x.tag in (W + "t", W + "footnoteReference"):
                t = x.text or "" if x.tag == W + "t" else "[^%s]" % ctx.labels.get(("footnote", x.get(W + "id")), "*")
                for i in open_:
                    text[i].append(t)
        for i in open_:
            text[i].append(" ")
    return {i: (w, "".join(text.get(i, [])).strip()) for i, w in where.items()}


def comments(ctx: Ctx) -> List[dict]:
    store = Comments(ctx)
    places = _comment_places(ctx)
    order = {i: n for n, i in enumerate(places)}
    threads: Dict[str, dict] = {}
    replies = []
    for c in store.all():
        cid = c.get(W + "id")
        d: Dict[str, Any] = {"id": int(cid), "author": c.get(W + "author") or "", "date": (c.get(W + "date") or "")[:16],
                             "text": "\n".join(office._para_text(p) for p in c.iter(W + "p")).strip()}
        up = store.parent(c)
        if up is not None:
            replies.append((up.get(W + "id"), d))
            continue
        where, anchor = places.get(cid, ("", ""))
        threads[cid] = {"id": d.pop("id"), "where": where or "no place in the text", "anchor": _short(anchor, 300), **d}
        if store.resolved(c):
            threads[cid]["resolved"] = True
    for up_id, d in replies:
        if up_id in threads:
            threads[up_id].setdefault("replies", []).append(d)
    return [threads[k] for k in sorted(threads, key=lambda k: order.get(k, 1 << 30))]


def comment(data: bytes, wishes: List[dict], author: str, initials: str) -> Tuple[bytes, List[str]]:
    if not wishes:
        raise EditError("No comments given.")
    ctx = Ctx(office._open_docx(data), "direct", author)
    store = Comments(ctx)
    done = []
    for n, c in enumerate(wishes, 1):
        op = c.get("op") or "add"
        try:
            text = (c.get("text") or "").strip()
            if op in ("add", "reply") and not text:
                raise EditError("empty comment text.")
            if op == "add":
                done.append(_add(ctx, c, text, author, initials))
                store = Comments(ctx) if store.main is None else store
                continue
            if c.get("id") is None:
                raise EditError("'id' is needed (from read_file).")
            old = store.get(c["id"])
            top = store.parent(old)
            top = old if top is None else top
            if op == "reply":
                new = ctx.doc.comments.add_comment(text=text, author=author, initials=initials)._comment_elm
                up = store.ex(top, make=True)
                x = store.ex(new, make=True)
                x.set(W15 + "paraIdParent", up.get(W15 + "paraId"))
                x.set(W15 + "done", up.get(W15 + "done") or "0")
                cid = new.get(W + "id")
                for a in store.anchors(top.get(W + "id")):
                    if a.tag == W + "commentReference":
                        run = deepcopy(a.getparent())
                        for k in list(run):
                            if k.tag not in (W + "rPr", W + "commentReference"):
                                run.remove(k)
                        run.find(W + "commentReference").set(W + "id", cid)
                        a.getparent().addnext(run)
                    else:
                        a.addnext(_el("w:" + a.tag.split("}")[1], id=cid))
                done.append("comment %s: replied %r" % (c["id"], text))
            elif op in ("resolve", "reopen"):
                store.ex(top, make=True).set(W15 + "done", "1" if op == "resolve" else "0")
                done.append("comment %s: %s" % (c["id"], "resolved" if op == "resolve" else "reopened"))
            elif op == "delete":
                gone = [old] + ([k for k in store.all() if store.parent(k) is old] if top is old else [])
                for k in reversed(gone):
                    store.remove(k.get(W + "id"))
                done.append("comment %s: deleted%s" % (c["id"], " with %d replies" % (len(gone) - 1) if len(gone) > 1 else ""))
            else:
                raise EditError("unknown op %r (use add, reply, resolve, reopen, delete)." % op)
        except EditError as err:
            raise EditError("Comment %d: %s Nothing was saved." % (n, err))
    store.write()
    ctx.notes_changed = any(c.get("footnote") is not None or (c.get("op") or "add") != "add" for c in wishes) and ctx.root is not None
    return wordedit.finish(ctx), done


def _add(ctx: Ctx, c: dict, text: str, author: str, initials: str) -> str:
    if c.get("footnote") is not None:
        # Word does not show comments inside footnotes: attach it to the mark in the text and quote the words
        k, ref, note = wordedit._note(ctx, c)
        if c.get("anchor"):
            wordedit.locate(ctx, wordedit._note_para(ctx, k, note, c["anchor"]), c["anchor"])
            text = "«%s»: %s" % (c["anchor"], text)
        run = ref.getparent()
        _attach(ctx, run, run, text, author, initials)
        return "footnote %d: comment at the footnote mark%s" % (k, " on %r" % c["anchor"] if c.get("anchor") else "")
    else:
        i = c.get("paragraph")
        if not isinstance(i, int) or isinstance(i, bool) or not 0 <= i < len(ctx.paras):
            raise EditError("paragraph %r does not exist." % i)
        p, where = ctx.paras[i], "¶%d" % i
    if c.get("anchor"):
        a, b = wordedit.locate(ctx, p, c["anchor"])
        segs = wordedit._between(ctx, p, a, b)
    else:
        segs = [s for s in ctx.segs(p) if not (s.kind == "x" and s.els[0].find(W + "footnoteRef") is not None)]
    if not segs:
        raise EditError("%s has no text to attach a comment to." % where)
    _attach(ctx, segs[0].els[0], segs[-1].els[-1], text, author, initials)
    return "%s: comment on %r" % (where, c.get("anchor") or "the whole paragraph")


def _attach(ctx: Ctx, first: Any, last: Any, text: str, author: str, initials: str) -> None:
    cid = str(ctx.doc.comments.add_comment(text=text, author=author, initials=initials).comment_id)
    first.addprevious(_el("w:commentRangeStart", id=cid))
    end = _el("w:commentRangeEnd", id=cid)
    last.addnext(end)
    run = _el("w:r")
    rpr = _el("w:rPr")
    rpr.append(_el("w:rStyle", val="CommentReference"))
    run.append(rpr)
    run.append(_el("w:commentReference", id=cid))
    end.addnext(run)


# =========================================================================== find and replace everywhere

def _hits(ctx: Ctx, find: str, match_case: bool, whole_word: bool, where: str) -> List[Tuple[str, Any, int, int, str, bool]]:
    """(place, paragraph, from, to, snippet, can be changed)"""
    if not find:
        raise EditError("The text to find is empty.")
    out = []
    want = find if match_case else find.lower()
    for place, nid, p in _stories(ctx):
        if (where == "text" and nid) or (where == "footnotes" and not nid):
            continue
        segs = ctx.segs(p)
        spots: List[Tuple[int, int, int, wordedit.Seg]] = []        # string from, to, position, segment
        text, pos = "", 0
        for s in segs:
            shown = s.inner if s.kind == "x" else ("" if s.kind == "ref" else s.text)
            spots.append((len(text), len(text) + len(shown), pos, s))
            text += shown
            pos += wordedit._width(s)
        hay = text if match_case else text.lower()
        if len(hay) != len(text):
            hay = "".join(ch.lower() if len(ch.lower()) == 1 else ch for ch in text)
        i = hay.find(want)
        while i >= 0:
            j = i + len(find)
            ok = not whole_word or not ((i and text[i - 1].isalnum() and text[i].isalnum())
                                        or (j < len(text) and text[j].isalnum() and text[j - 1].isalnum()))
            if ok:
                a = b = -1
                free = True
                for f, t, at, s in spots:
                    if f < j and t > i and s.kind == "x":
                        free = False
                    if f <= i < t:
                        a = at + (i - f if s.kind == "t" else 0)
                    if f < j <= t:
                        b = at + (j - f if s.kind == "t" else 1)
                # a footnote mark in the middle of the words
                free = free and not any(s.kind == "ref" and i < f < j for f, t, at, s in spots)
                snip = ("…" if i > 40 else "") + text[max(0, i - 40):i] + "»" + text[i:j] + "«" + text[j:j + 40] + \
                    ("…" if j + 40 < len(text) else "")
                out.append((place, p, a, b, snip.replace("\n", " "), free))
                i = hay.find(want, j)
            else:
                i = hay.find(want, i + 1)
    return out


def replace_everywhere(data: bytes, version: str, find: str, replace: str, mode: str, author: str, *, match_case: bool = True,
                       whole_word: bool = False, where: str = "all", preview_id: Optional[str] = None,
                       only: Optional[List[int]] = None, info: Optional[dict] = None) -> Tuple[Optional[bytes], dict]:
    """Without preview_id: (None, all hits). With the preview_id of exactly this search: (new file, changes)."""
    if where not in ("all", "text", "footnotes"):
        raise EditError("where must be all, text or footnotes.")
    if mode not in ("direct", "tracked"):
        raise EditError("mode must be 'direct' or 'tracked' (ask the user which one).")
    plain, flags, marked = wordedit.parse_markup(replace)
    if wordedit.MARK.search(find + plain):
        raise EditError("Footnote marks like [^12] can't be used here; use edit_word.")
    if plain == find and not marked:
        raise EditError("The new text is the same as the old one.")
    ctx = Ctx(office._open_docx(data), mode, author)
    hits = _hits(ctx, find, match_case, whole_word, where)
    token = hashlib.sha256(json.dumps([version, find, replace, match_case, whole_word, where, mode]).encode()).hexdigest()[:12]
    if preview_id is None:
        res: Dict[str, Any] = {"matches": len(hits), "hits": []}
        used = 0
        for n, (place, _, _, _, snip, free) in enumerate(hits, 1):
            used += len(snip) + 20
            if used > office.MAX_TEXT:
                res["more"] = "%d further hits are not listed. Use a longer text, or where='text' / 'footnotes'." % (len(hits) - n + 1)
                break
            res["hits"].append({"n": n, "where": place, "snippet": snip,
                                **({} if free else {"skipped": "in or across a field, link, tracked change or footnote mark"})})
        if hits:
            res["preview_id"] = token
            res["note"] = ("Nothing was changed. Show the user the hits and ask; after a yes, call again with the same values and "
                           "this preview_id ('only' = hit numbers, if not all).")
        else:
            res["note"] = "Not found. Nothing was changed."
        return None, res
    if preview_id != token:
        raise EditError("This preview_id does not belong to this search and this version of the file. Make a new preview. "
                        "Nothing was saved.")
    if only is not None and (not only or any(n not in range(1, len(hits) + 1) for n in only)):
        raise EditError("'only' must contain hit numbers from the preview (1-%d). Nothing was saved." % len(hits))
    picked = [(n, h) for n, h in enumerate(hits, 1) if (only is None or n in only)]
    skipped = [n for n, h in picked if not h[5]]
    done = []
    for n, (place, p, a, b, _, free) in reversed(picked):
        if free:
            try:
                wordedit.replace_at(ctx, p, a, b, replace)
            except EditError as err:
                if "same as the old" in str(err):
                    continue
                raise EditError("Hit %d (%s): %s Nothing was saved." % (n, place, err))
            done.append(place)
    if not done:
        raise EditError("None of these places can be changed (fields, links, tracked changes). Nothing was saved.")
    ctx.notes_changed = any(x.startswith("footnote") for x in done)
    res = {"replaced": len(done), "changes": ["replaced %r with %r in %d places: %s" % (
        find, replace, len(done), ", ".join(sorted(set(done), key=lambda x: (x[0] == "f", int("".join(
            ch for ch in x if ch.isdigit()) or 0)))))]}
    if skipped:
        res["skipped"] = skipped
    if info is not None and ctx.warnings:
        info["warnings"] = sorted(set(ctx.warnings))
    return wordedit.finish(ctx), res
