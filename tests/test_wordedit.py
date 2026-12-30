"""Footnotes, formatting and replacing in Word documents (invented text only)."""

from __future__ import annotations

import io
import re
import zipfile

import pytest
from lxml import etree

from test_connector import W, call, connect, live, texts  # noqa: F401
import docx
import office
import textindex
import wordedit
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

I = "<w:rPr><w:i/><w:iCs/></w:rPr>"


def run(text, rpr=""):
    return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, text)


def ref(i):
    return '<w:r><w:rPr><w:rStyle w:val="Funotenzeichen"/></w:rPr><w:footnoteReference w:id="%d"/></w:r>' % i


def note(i, body):
    return ('<w:footnote w:id="%d"><w:p><w:pPr><w:pStyle w:val="Funotentext"/></w:pPr><w:r><w:rPr><w:rStyle '
            'w:val="Funotenzeichen"/></w:rPr><w:footnoteRef/></w:r>%s</w:p></w:footnote>' % (i, body))


PARAS = [
    run("Einleitung ohne Note."),
    run("Der Bach fliesst ") + run("sehr langsam", I) + run(" ins Tal.") + ref(7) + run(" Dann folgt die ")
    + run("Mühle") + run(", so Huber.") + ref(3) + run(" Schluss (Anm. 3)."),
    run("Am Ende steht das Zeichen.") + ref(12),
    run("Kein Zeichen hier, aber Raum für eines."),
]
NOTES = {3: run(" ") + run("Huber", I) + run(", Mühlen, S. 616. Zweiter Satz (Anm. 1)."),
         7: run(" ") + run("Meier", I) + run(", Bäche, S. 5."),
         12: run(" Vgl. Huber (Anm. 2), S. 9; Meier (Anm. 1, 3), N 51.")}


def build(paras=PARAS, notes=NOTES, sect=""):
    d = docx.Document()
    body = d.element.body
    for x in paras:
        body.insert(len(body) - 1, parse_xml("<w:p %s>%s</w:p>" % (nsdecls("w"), x)))
    for sid, typ, name, extra in (("Funotenzeichen", "character", "footnote reference",
                                   '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'),
                                  ("Funotentext", "paragraph", "footnote text", "")):
        d.styles.element.append(parse_xml('<w:style %s w:type="%s" w:styleId="%s"><w:name w:val="%s"/>%s</w:style>'
                                          % (nsdecls("w"), typ, sid, name, extra)))
    if notes is not None:
        xml = ('<w:footnotes %s><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
               '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p>'
               '</w:footnote>%s</w:footnotes>' % (nsdecls("w"), "".join(note(i, b) for i, b in notes.items())))
        d.part.relate_to(Part(PackURI("/word/footnotes.xml"), wordedit.CT_NOTES, xml.encode(), d.part.package),
                         wordedit.REL_NOTES)
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


def notes(data):
    return office._footnotes(docx.Document(io.BytesIO(data)))


def part(data, name):
    return zipfile.ZipFile(io.BytesIO(data)).read(name).decode()


def edit(data, mode="direct", info=None, **e):
    return office.word_edit(data, [e], mode, "N", info)[0]


def looks(data, n=None, footnote=None):
    """[(text, formats)] of a paragraph or footnote"""
    d = docx.Document(io.BytesIO(data))
    p = office._word_paragraphs(d)[n] if footnote is None else \
        [x for k, x, _ in wordedit.notes_in_order(d) if k == footnote][0].find(W + "p")
    out = []
    for r in p.iter(W + "r"):
        t = "".join(x.text or "" for x in r.iter(W + "t"))
        if t:
            f = "".join(k.tag.split("}")[1] + " " for k in (r.find(W + "rPr") if r.find(W + "rPr") is not None else [])
                        if not k.tag.endswith(("Cs", "Change")))
            if out and out[-1][1] == f.strip():
                out[-1] = (out[-1][0] + t, f.strip())
            else:
                out.append((t, f.strip()))
    return out


def resolve(data, accept):
    """Accept or reject every tracked change, to compare with the expected texts."""
    d = docx.Document(io.BytesIO(data))
    pt = wordedit._notes_part(d)
    root = wordedit._notes_root(pt) if pt is not None else None
    gone, kept = ("del", "ins") if accept else ("ins", "del")
    for tree in [d.element] + ([root] if root is not None else []):
        for x in list(tree.iter(W + gone)):
            if x.getparent().tag != W + "rPr":
                x.getparent().remove(x)
        for x in list(tree.iter(W + kept)):
            if x.getparent().tag == W + "rPr":
                continue
            for t in x.iter(W + "delText"):
                t.tag = W + "t"
            for c in list(x):
                x.addprevious(c)
            x.getparent().remove(x)
        for ch in list(tree.iter(W + "rPrChange")):
            rpr = ch.getparent()
            if accept:
                rpr.remove(ch)
            else:
                rpr.getparent().replace(rpr, ch[0])
    if root is not None:
        pt._blob = etree.tostring(root)
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


# --------------------------------------------------------------------------- reading

def test_visible_numbers_not_ids():
    data = build()
    assert texts(data)[1].count("[^1]") == 1 and "Huber.[^2]" in texts(data)[1] and texts(data)[2].endswith("[^3]")
    assert [n.split(" ")[0] for n in notes(data)] == ["[^1]", "[^2]", "[^3]"]
    assert notes(data)[0] == "[^1] Meier, Bäche, S. 5." and "Huber, Mühlen" in notes(data)[1]
    units = dict(textindex.extract(".docx", data)[0])
    assert "Meier, Bäche" in units["footnote 1"] and "footnote 7" not in units


def test_all_footnotes_readable_in_parts(monkeypatch):
    ids = list(range(1, 41))
    data = build(["".join(run("Wort%d" % i) + ref(i) for i in ids)], {i: run(" Note %d " % i + "x" * 50) for i in ids})
    monkeypatch.setattr(office, "MAX_TEXT", 1500)
    res = office.word_read(data)
    seen = res["footnotes"].split("\n")
    assert res["footnotes_total"] == 40 and "more_footnotes" in res
    while "more_footnotes" in res:
        res = office.word_read(data, footnotes_start=int(re.search(r"=(\d+)", res["more_footnotes"]).group(1)))
        assert "text" not in res
        seen += res["footnotes"].split("\n")
    assert [int(re.match(r"\[\^(\d+)\]", s).group(1)) for s in seen] == ids
    with pytest.raises(office.EditError):
        office.word_read(data, footnotes_start=41)


def test_restarting_numbers_are_announced():
    d = docx.Document(io.BytesIO(build()))
    d.element.body.sectPr.insert(0, parse_xml('<w:footnotePr %s><w:numRestart w:val="eachPage"/></w:footnotePr>' % nsdecls("w")))
    buf = io.BytesIO()
    d.save(buf)
    assert "restarts" in office.word_read(buf.getvalue())["numbering"]
    assert "numbering" not in office.word_read(build())


# --------------------------------------------------------------------------- footnote text

@pytest.mark.parametrize("mode", ["direct", "tracked"])
def test_footnote_replace_part_and_whole(mode):
    data = build()
    new = edit(data, mode, op="footnote_replace", footnote=2, find="S. 616", replace="S. 617–619")
    assert notes(new)[1] == "[^2] Huber, Mühlen, S. 617–619. Zweiter Satz (Anm. 1)."
    assert ("Huber", "i") in looks(new, footnote=2)
    assert notes(new)[0] == notes(data)[0] and notes(new)[2] == notes(data)[2]
    assert texts(new) == texts(data)
    whole = edit(data, mode, op="footnote_replace", footnote=1, text="*Frei*, Neues Werk, S. 1 (5 \\* 3).")
    assert notes(whole)[0] == "[^1] Frei, Neues Werk, S. 1 (5 * 3)."
    assert "footnoteRef/" in part(whole, "word/footnotes.xml").split('w:id="7"')[1].split("</w:footnote>")[0]
    assert looks(whole, footnote=1)[1][0] == "Frei" and "i" in looks(whole, footnote=1)[1][1]
    if mode == "tracked":
        assert "<w:ins " in part(new, "word/footnotes.xml") and "<w:ins " not in part(new, "word/document.xml")
        for x in (new, whole):
            assert notes(resolve(x, False)) == notes(data) and notes(resolve(x, True)) == notes(x)
            assert looks(resolve(x, False), footnote=2) == looks(data, footnote=2)


def test_footnote_errors_save_nothing():
    data = build()
    for bad, match in (({"footnote": 4, "find": "x"}, "does not exist"), ({"footnote": 0, "find": "x"}, "does not exist"),
                       ({"footnote": 2, "find": "S"}, "times"), ({"footnote": 2, "find": "zzz"}, "not found"),
                       ({"footnote": 2, "text": " "}, "empty"), ({"footnote": 2, "text": "a", "find": "S."}, "either")):
        with pytest.raises(office.EditError, match=match):
            edit(data, op="footnote_replace", **bad)
    field = {**NOTES, 3: run(" ") + '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>ADDIN X</w:instrText></w:r>'
             '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run("Zitat") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
             + run(", S. 3.")}
    with pytest.raises(office.EditError, match="field"):
        edit(build(notes=field), op="footnote_replace", footnote=2, text="neu")
    with pytest.raises(office.EditError, match="field"):
        edit(build(notes=field), op="footnote_replace", footnote=2, find="Zitat", replace="neu")
    new = edit(build(notes=field), op="footnote_replace", footnote=2, find="S. 3", replace="S. 4")
    assert "ADDIN X" in part(new, "word/footnotes.xml") and notes(new)[1] == "[^2] Zitat, S. 4."


# --------------------------------------------------------------------------- insert, delete, move

@pytest.mark.parametrize("mode", ["direct", "tracked"])
@pytest.mark.parametrize("para,after,number,expected", [
    (1, "die Mühle", 2, "Der Bach fliesst sehr langsam ins Tal.[^1] Dann folgt die Mühle[^2], so Huber.[^3] Schluss (Anm. 3)."),
    (1, "Tal.", 1, "Der Bach fliesst sehr langsam ins Tal.[^1][^2] Dann folgt die Mühle, so Huber.[^3] Schluss (Anm. 3)."),
    (1, "Tal.[^1]", 2, "Der Bach fliesst sehr langsam ins Tal.[^1][^2] Dann folgt die Mühle, so Huber.[^3] Schluss (Anm. 3)."),
    (0, "ohne Note.", 1, "Einleitung ohne Note.[^1]"),
    (2, "Zeichen.[^3]", 4, "Am Ende steht das Zeichen.[^3][^4]"),
])
def test_insert(mode, para, after, number, expected):
    data = build()
    info = {}
    new, done = office.word_edit(data, [{"op": "footnote_insert", "paragraph": para, "after": after,
                                         "text": "*Neu*, S. 1."}], mode, "N", info)
    assert texts(new)[para] == expected and "footnote %d" % number in done[0]
    got = notes(new)
    assert got[number - 1] == "[^%d] Neu, S. 1." % number and len(got) == 4
    assert [x.split(" ", 1)[1] for x in got if "Neu, S. 1." not in x] == [x.split(" ", 1)[1] for x in notes(data)]
    assert ("Neu", "i") in looks(new, footnote=number)
    xml = part(new, "word/footnotes.xml")
    assert 'w:val="Funotentext"' in xml.split('w:id="13"')[1] and 'w:val="Funotenzeichen"' in xml.split('w:id="13"')[1]
    if number <= 3:
        assert info["check_references"]["places"]
    else:
        assert "check_references" not in info
    if mode == "tracked":
        assert texts(resolve(new, False)) == texts(data) and texts(resolve(new, True)) == texts(new)


@pytest.mark.parametrize("mode", ["direct", "tracked"])
def test_first_footnote_creates_the_part(mode):
    data = build(paras=[run("Text ohne alles.")], notes=None)
    assert "word/footnotes.xml" not in zipfile.ZipFile(io.BytesIO(data)).namelist()
    new = edit(data, mode, op="footnote_insert", paragraph=0, after="ohne", text="Erste Note.")
    assert texts(new) == ["Text ohne[^1] alles."] and notes(new) == ["[^1] Erste Note."]
    assert wordedit.CT_NOTES in part(new, "[Content_Types].xml")
    assert "relationships/footnotes" in part(new, "word/_rels/document.xml.rels")
    assert 'w:type="separator"' in part(new, "word/footnotes.xml")
    settings = part(new, "word/settings.xml")
    assert "<w:footnotePr>" in settings and settings.index("<w:footnotePr>") < settings.index("<w:compat>")
    # a document without any footnote styles gets them
    d = docx.Document()
    d.add_paragraph("Nackt.")
    buf = io.BytesIO()
    d.save(buf)
    bare = edit(buf.getvalue(), op="footnote_insert", paragraph=0, after="Nackt.", text="N.")
    assert 'w:val="footnote text"' in part(bare, "word/styles.xml") and "superscript" in part(bare, "word/styles.xml")
    again = edit(bare, op="footnote_insert", paragraph=0, after="Nackt.[^1]", text="M.")
    assert notes(again) == ["[^1] N.", "[^2] M."] and part(again, "word/styles.xml").count('w:val="footnote text"') == 1


def test_delete_direct_and_tracked():
    data = build()
    info = {}
    new = edit(data, info=info, op="footnote_delete", footnote=1)
    assert "Tal. Dann" in texts(new)[1] and [n[:12] for n in notes(new)] == ["[^1] Huber, ", "[^2] Vgl. Hu"]
    assert 'w:id="7"' not in part(new, "word/footnotes.xml") and 'w:id="7"' not in part(new, "word/document.xml")
    places = "\n".join(info["check_references"]["places"])
    assert "¶1: " in places and "3 is now 2" in places and "1 is deleted" in places and "N 51" not in places.split("(")[0]
    assert texts(new)[1].endswith("(Anm. 3).")          # nothing changed automatically
    last = edit(data, op="footnote_delete", footnote=3)     # at the end of a paragraph
    assert texts(last)[2] == "Am Ende steht das Zeichen." and len(notes(last)) == 2
    tr = edit(data, "tracked", op="footnote_delete", footnote=1)
    assert "(deletion tracked)" in notes(tr)[0]
    assert texts(resolve(tr, False)) == texts(data) and notes(resolve(tr, False)) == notes(data)
    assert "Tal. Dann" in texts(resolve(tr, True))[1]
    with pytest.raises(office.EditError, match="already marked"):
        edit(tr, op="footnote_delete", footnote=1)
    with pytest.raises(office.EditError, match="already deleted"):
        office.word_edit(data, [{"op": "footnote_delete", "footnote": 1}] * 2, "direct", "N")


def test_move():
    data = build()
    info = {}
    new = edit(data, info=info, op="footnote_move", footnote=2, paragraph=1, after="Mühle")
    assert "Mühle[^2], so Huber. Schluss" in texts(new)[1] and notes(new) == notes(data) and not info
    end = edit(data, info=info, op="footnote_move", footnote=1, paragraph=3, after="Raum")
    assert texts(end)[3] == "Kein Zeichen hier, aber Raum[^3] für eines." and "ins Tal. Dann" in texts(end)[1]
    assert notes(end)[2] == "[^3] Meier, Bäche, S. 5." and "1 is now 3" in "\n".join(info["check_references"]["places"])
    assert part(end, "word/footnotes.xml") == part(data, "word/footnotes.xml") or notes(end)[0][5:] == notes(data)[1][5:]
    with pytest.raises(office.EditError, match="direct"):
        edit(data, "tracked", op="footnote_move", footnote=2, paragraph=1, after="Mühle")
    with pytest.raises(office.EditError, match="not found"):
        edit(data, op="footnote_move", footnote=2, paragraph=1, after="gibt es nicht")


def test_numbers_stay_those_of_the_last_read():
    new, done = office.word_edit(build(), [
        {"op": "footnote_insert", "paragraph": 0, "after": "Note.", "text": "Ganz neu."},
        {"op": "footnote_delete", "footnote": 1},
        {"op": "footnote_replace", "footnote": 2, "find": "616", "replace": "700"},
        {"op": "footnote_move", "footnote": 3, "paragraph": 3, "after": "hier,"}], "direct", "N")
    assert notes(new)[0] == "[^1] Ganz neu." and "S. 700" in notes(new)[1] and "Vgl. Huber" in notes(new)[2]
    assert "hier,[^3] aber" in texts(new)[3] and texts(new)[2] == "Am Ende steht das Zeichen."


NOTEREF = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NOTEREF _Ref1 \\h </w:instrText>'
           '</w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run("1") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>')


def test_cross_references_survive():
    marked = '<w:bookmarkStart w:id="4" w:name="_Ref1"/>' + ref(7) + '<w:bookmarkEnd w:id="4"/>'
    data = build([run("Eins") + marked + run(" zwei.") + ref(3), run("Siehe Note ") + NOTEREF + run(" oben.")],
                 {k: NOTES[k] for k in (3, 7)})
    for mode in ("direct", "tracked"):
        with pytest.raises(office.EditError, match="cross-reference"):
            edit(data, mode, op="footnote_delete", footnote=1)
    info = {}
    new = edit(data, info=info, op="footnote_move", footnote=1, paragraph=1, after="oben.")
    xml = part(new, "word/document.xml")
    assert re.search(r'<w:bookmarkStart w:id="4" w:name="_Ref1"/><w:r>(?:(?!</w:r>).)*w:id="7"/></w:r><w:bookmarkEnd w:id="4"/>', xml)
    assert "NOTEREF _Ref1" in xml and "F9" in info["check_references"]["cross_references"]
    # behind the field, not inside it; inside is refused
    new = edit(data, op="footnote_insert", paragraph=1, after="Note 1", text="x")
    assert texts(new)[1] == "Siehe Note 1[^3] oben."
    assert part(new, "word/document.xml").index('fldCharType="end"') < part(new, "word/document.xml").index('w:id="8"')


# --------------------------------------------------------------------------- replace

def test_replace_keeps_italic_words():
    data = build()
    new = edit(data, op="replace", paragraph=1, find="Der Bach fliesst sehr langsam ins Tal",
               replace="Der Fluss fliesst sehr langsam ins Tal")
    assert looks(new, 1)[:3] == [("Der Fluss fliesst ", ""), ("sehr langsam", "i"), (
        " ins Tal. Dann folgt die Mühle, so Huber. Schluss (Anm. 3).", "")]
    new = edit(data, op="replace", paragraph=1, find="fliesst sehr langsam ins", replace="fliesst sehr schnell ins")
    assert ("sehr schnell", "i") in looks(new, 1)
    info = {}
    new = edit(data, info=info, op="replace", paragraph=1, find="fliesst sehr langsam", replace="ruht")
    assert "mixed formatting" in info["warnings"][0] and "ruht" in looks(new, 1)[0][0]
    tr = edit(data, "tracked", op="replace", paragraph=1, find="Der Bach fliesst sehr", replace="Der Fluss fliesst sehr")
    xml = part(tr, "word/document.xml")
    assert re.findall(r"<w:delText[^>]*>([^<]*)", xml) == ["Bach"] and texts(resolve(tr, False)) == texts(data)


@pytest.mark.parametrize("mode", ["direct", "tracked"])
def test_replace_on_both_sides_of_a_mark(mode):
    data = build()
    new = edit(data, mode, op="replace", paragraph=1, find="ins Tal.[^1] Dann folgt", replace="zum See.[^1] Danach folgt")
    assert "zum See.[^1] Danach folgt die Mühle" in texts(new)[1] and notes(new) == notes(data)
    two = edit(data, mode, op="replace", paragraph=1, find="Tal.[^1] Dann folgt die Mühle, so Huber.[^2] Schluss",
               replace="Meer.[^1] Bald folgt die Mühle, so Frei.[^2] Ende")
    assert "Meer.[^1] Bald folgt die Mühle, so Frei.[^2] Ende (" in texts(two)[1]
    if mode == "tracked":
        for x in (new, two):
            assert texts(resolve(x, False)) == texts(data)
            assert looks(resolve(x, False), 1) == looks(data, 1)


def test_mark_can_move_to_other_words():
    data = build()
    args = dict(op="replace", paragraph=1, find="Dann folgt die Mühle, so Huber.[^2] Schluss",
                replace="Dann[^2] folgt die Mühle, so Huber. Schluss")
    new = edit(data, **args)
    assert "Dann[^2] folgt die Mühle, so Huber. Schluss" in texts(new)[1] and notes(new) == notes(data)
    both = edit(data, op="replace", paragraph=1, find="langsam ins Tal.[^1] Dann folgt die Mühle, so Huber.[^2]",
                replace="langsam[^1] ins Tal. Dann folgt[^2] die Mühle, so Huber.")
    assert "sehr langsam[^1] ins Tal. Dann folgt[^2] die Mühle, so Huber. Schluss" in texts(both)[1]
    late = edit(data, op="replace", paragraph=1, find="Tal.[^1] Dann folgt die Mühle, so Huber.[^2] Schluss",
                replace="Tal. Dann folgt die Mühle[^1], so Huber. Schluss[^2]")
    assert "Tal. Dann folgt die Mühle[^1], so Huber. Schluss[^2] (Anm" in texts(late)[1]
    with pytest.raises(office.EditError, match="tracked change"):
        edit(data, "tracked", **args)
    for bad, match in (("Dann folgt die Mühle, so Huber. Schluss", "must contain"),
                       ("Dann[^2] folgt[^2]", "same order"), ("Dann[^2][^3]", "not in the old text")):
        with pytest.raises(office.EditError, match=match):
            edit(data, **{**args, "replace": bad})
    with pytest.raises(office.EditError, match="same order"):
        edit(data, op="replace", paragraph=1, find="Tal.[^1] Dann folgt die Mühle, so Huber.[^2]", replace="a[^2] b[^1]")


@pytest.mark.parametrize("seed", range(4))
def test_random_replacements(seed):
    """Whatever the change: the text is as asked, notes stay, and rejecting tracked changes restores everything."""
    import random
    rnd = random.Random(seed)
    words = ["der", "Bach", "die", "Mühle", "und", "Tal", "S.", "7", "nicht", "(alt)"]
    for _ in range(20):
        spans, ids = [], []
        for k in range(rnd.randint(2, 6)):
            spans.append(run(" ".join(rnd.choices(words, k=rnd.randint(1, 3))) + " ", rnd.choice(["", "", I])))
            if rnd.random() < 0.4:
                ids.append(k + 1)
                spans.append(ref(k + 1))
        data = build(["".join(spans)], {i: run(" N%d" % i) for i in ids})
        old = texts(data)[0]
        toks = re.findall(r"\[\^\d+\]|[^\s\[]+|\s", old)
        a = rnd.randrange(len(toks))
        b = rnd.randint(a + 1, len(toks))
        find = "".join(toks[a:b])
        fresh = [t if rnd.random() < 0.6 or t.startswith("[^") else rnd.choice(words + ["", "x y"]) for t in toks[a:b]]
        marks = [t for t in fresh if t.startswith("[^")]
        shuffled = [t for t in fresh if not t.startswith("[^")]
        for pos, m in zip(sorted(rnd.randint(0, len(shuffled)) for _ in marks), marks):
            shuffled.insert(min(pos + marks.index(m), len(shuffled)), m)
        if old.count(find) != 1:
            continue
        for new, modes in ((fresh, ("direct", "tracked")), (shuffled, ("direct", "tracked"))):
            want = "".join(new)
            for mode in modes:
                try:
                    out = edit(data, mode, op="replace", paragraph=0, find=find, replace=want)
                except office.EditError as e:
                    assert "same as the old" in str(e) or "tracked change" in str(e) or "times" in str(e)
                    continue
                assert texts(out)[0] == old.replace(find, want), (old, find, want, mode)
                assert notes(out) == notes(data)
                if mode == "tracked":
                    assert looks(resolve(out, False), 0) == looks(data, 0) and texts(resolve(out, True)) == texts(out)


def test_markup():
    assert wordedit.parse_markup("a *b* **c** ***d*** \\*e")[0] == "a b c d *e"
    assert wordedit.parse_markup("**a *b* c**")[1] == ["b", "b", "bi", "b", "b"]
    for bad in ("a * b", "a *b", "**b*", "* b*", "a**", "****", "5 * 3 * 2"):
        with pytest.raises(office.EditError):
            wordedit.parse_markup(bad)
    data = build()
    for mode in ("direct", "tracked"):
        new = edit(data, mode, op="replace", paragraph=3, find="Kein Zeichen hier", replace="Kein *Zeichen* **da** \\*")
        assert texts(new)[3].startswith("Kein Zeichen da *,")
        assert ("Zeichen", "i") in looks(new, 3) and ("da", "b") in looks(new, 3)
        if mode == "tracked":
            assert looks(resolve(new, False), 3) == looks(data, 3) and "rPrChange" in part(new, "word/document.xml")
        ins = edit(data, mode, op="insert_after", paragraph=1, text="Ein *kursives* Wort.")
        assert looks(ins, 2) == [("Ein ", ""), ("kursives", "i"), (" Wort.", "")]
    with pytest.raises(office.EditError, match="footnote mark"):
        edit(data, op="insert_after", paragraph=1, text="Neu[^1].")


# --------------------------------------------------------------------------- format

@pytest.mark.parametrize("fmt,tag", [({"italic": True}, "i"), ({"bold": True}, "b"), ({"underline": True}, "u"),
                                     ({"strikethrough": True}, "strike"), ({"small_caps": True}, "smallCaps"),
                                     ({"position": "superscript"}, "vertAlign"), ({"position": "subscript"}, "vertAlign"),
                                     ({"highlight": "yellow"}, "highlight")])
@pytest.mark.parametrize("mode", ["direct", "tracked"])
def test_format_on_and_off(fmt, tag, mode):
    data = build()
    off = {k: {"position": "normal", "highlight": "none"}.get(k, False) for k in fmt}
    on = edit(data, mode, op="format", paragraph=3, find="Raum", format=fmt)
    assert ("Raum", tag) in looks(on, 3) and texts(on) == texts(data)
    with pytest.raises(office.EditError, match="already"):
        edit(on, op="format", paragraph=3, find="Raum", format=fmt)
    if mode == "tracked":
        assert looks(resolve(on, False), 3) == looks(data, 3)
        on = resolve(on, True)
    assert looks(edit(on, op="format", paragraph=3, find="Raum", format=off), 3) == looks(data, 3)
    fn = edit(data, mode, op="format", footnote=2, find="Mühlen", format=fmt)
    assert ("Mühlen", tag) in looks(fn, footnote=2) and notes(fn) == notes(data)


def test_format_details():
    data = build()
    # over a footnote mark; the mark itself keeps its look
    new = edit(data, op="format", paragraph=1, find="Tal.[^1] Dann", format={"bold": True, "italic": True})
    assert ("Tal. Dann", "b i") in looks(new, 1) and part(new, "word/document.xml").count('Funotenzeichen"/></w:rPr>') == 3
    part_off = edit(data, op="format", paragraph=1, find="langsam", format={"italic": False})
    assert looks(part_off, 1)[1:3] == [("sehr ", "i"), ("langsam ins Tal. Dann folgt die Mühle, so Huber. Schluss (Anm. 3).", "")]
    # italic that comes from the style is switched off explicitly
    d = docx.Document()
    d.styles["Quote"].font.italic = True
    d.add_paragraph("Zitat im Text", style="Quote")
    buf = io.BytesIO()
    d.save(buf)
    q = edit(buf.getvalue(), op="format", paragraph=0, find="im", format={"italic": False})
    assert '<w:i w:val="0"/>' in part(q, "word/document.xml")
    for bad in ({}, None, {"italic": "yes"}, {"highlight": "beige"}, {"position": "up"}, {"blink": True}):
        with pytest.raises(office.EditError):
            edit(data, op="format", paragraph=3, find="Raum", format=bad)


def test_page_break_hints_and_tabs_do_not_block():
    p = '<w:r><w:lastRenderedPageBreak/><w:t>Nach dem</w:t><w:tab/><w:t>Umbruch</w:t></w:r>'
    data = build([p])
    assert texts(data) == ["Nach dem\tUmbruch"]
    assert texts(edit(data, op="replace", paragraph=0, find="dem\tUmbruch", replace="jedem\tUmbruch")) == ["Nach jedem\tUmbruch"]


def test_comments_and_tracked_changes_survive():
    data = office.word_comment(build(), [{"paragraph": 1, "anchor": "Mühle", "text": "Welche?"}], "A", "A")[0]
    data = edit(data, "tracked", op="replace", paragraph=1, find="Schluss", replace="Ende")
    new = office.word_edit(data, [{"op": "footnote_move", "footnote": 2, "paragraph": 1, "after": "Mühle"},
                                  {"op": "footnote_insert", "paragraph": 1, "after": "Bach", "text": "x"},
                                  {"op": "replace", "paragraph": 1, "find": "Dann folgt die Mühle", "replace": "Es folgt die Mühle"}],
                           "direct", "N")[0]
    xml = part(new, "word/document.xml")
    assert office.word_read(new)["comments"][0]["text"] == "Welche?" and "commentRangeStart" in xml
    assert "<w:ins " in xml and "Schluss" in xml
    # text inside someone's tracked change is not touched silently
    with pytest.raises(office.EditError, match="tracked change"):
        edit(data, op="replace", paragraph=1, find="Ende", replace="x")


# --------------------------------------------------------------------------- the tool

def test_version_check_and_result(live):  # noqa: F811
    base, _, fake, audit, _ = live
    name = "Dummy/Mit Frage?.docx"
    fake.files["Dummy/Mit Frage&#x3f;.docx"] = build()
    fake.etag["Dummy/Mit Frage&#x3f;.docx"] = "e1"
    token = connect(base)
    res, raw = call(base, token, "read_file", path=name)
    assert not raw["isError"] and res["file"] == name and res["footnotes_total"] == 3
    listed, _ = call(base, token, "list_folder", path="Dummy")
    assert "Mit Frage?.docx" in [i["name"] for i in listed["items"]]
    args = dict(path=name, mode="direct", edits=[{"op": "footnote_insert", "paragraph": 0, "after": "Note.", "text": "x"}])
    _, raw = call(base, token, "edit_word", **args)
    assert raw["isError"]
    old = fake.files["Dummy/Mit Frage&#x3f;.docx"]
    fake.etag["Dummy/Mit Frage&#x3f;.docx"] = "e2"          # changed elsewhere after the read
    out, raw = call(base, token, "edit_word", version=res["version"], **args)
    assert raw["isError"] and "changed since" in out["error"] and fake.files["Dummy/Mit Frage&#x3f;.docx"] is old
    res, _ = call(base, token, "read_file", path=name, footnotes_start=2)
    assert res["footnotes"].startswith("[^2] Huber")
    out, raw = call(base, token, "edit_word", version=res["version"], **args)
    assert not raw["isError"] and out["check_references"]["places"] and "footnote 1" in out["changes"][0]
    out, raw = call(base, token, "edit_word", path=name, mode="tracked", version=out["version"],
                    edits=[{"op": "format", "footnote": 2, "find": "Bäche", "format": {"italic": True}}])
    assert not raw["isError"]
    _, raw = call(base, token, "edit_word", path=name, mode="direct", version=out["version"],
                  edits=[{"op": "replace", "paragraph": 1, "find": "fehlt", "replace": "x"}])
    assert raw["isError"]
    log = open(audit.path).read()
    assert "Bach" not in log and "Bäche" not in log and "1 change" in log       # never document contents


def test_old_word_index_entries_are_dropped(tmp_path):
    path = str(tmp_path / "i.sqlite")
    ix = textindex.TextIndex(path)
    ix.put("a", "v", "A/B.docx", [["footnote 7", "x"]], [])
    ix.put("b", "v", "A/C.pdf", [["page 1", "x"]], [])
    ix.db.execute("PRAGMA user_version = 0")
    ix.db.commit()
    ix = textindex.TextIndex(path)
    assert ix.get("a", "v") is None and ix.get("b", "v")
