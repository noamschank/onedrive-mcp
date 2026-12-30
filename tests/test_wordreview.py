"""Tracked changes, comments, and find and replace in Word documents (invented text only)."""

from __future__ import annotations

import io
import zipfile

import pytest

from test_connector import W, call, connect, live, texts  # noqa: F401
import docx
import office
import wordreview
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from test_wordedit import I, NOTES, PARAS, build, edit, looks, notes, part, ref, run


def tc(tag, body, who="Anna", i=1):
    return '<w:%s w:id="%d" w:author="%s" w:date="2026-01-02T10:00:00Z">%s</w:%s>' % (tag, i, who, body, tag)


def gone(text):
    return '<w:r><w:delText xml:space="preserve">%s</w:delText></w:r>' % text


def mark(tag, who="Anna"):
    return '<w:pPr><w:rPr><w:%s w:id="77" w:author="%s" w:date="2026-01-02T10:00:00Z"/></w:rPr></w:pPr>' % (tag, who)


def listed(data):
    return office.word_read(data, review_start=1).get("tracked_changes", [])


def settle(data, action, ids=None, **k):
    return wordreview.review(data, action, ids, not ids, **k)[0]


def xml(data, name="word/document.xml"):
    return part(data, name)


NO_CHANGES = ("<w:ins", "<w:del ", "rPrChange", "pPrChange", "delText", "moveFrom", "moveTo")


def test_list_and_settle_each_kind():
    data = build([
        run("Der ") + tc("del", gone("alte")) + tc("ins", run("neue")) + run(" Weg ") + tc("ins", run("ganz "), "Ben") + run("bergauf."),
        run("Hier ") + tc("del", gone("steht ")) + '<w:r><w:rPr><w:b/><w:rPrChange w:id="5" w:author="Ben" '
        'w:date="2026-01-02T10:00:00Z"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>fett</w:t></w:r>'])
    got = listed(data)
    assert [(c["id"], c["where"], c["type"], c["author"], c.get("old"), c.get("new")) for c in got] == [
        (1, "¶0", "replace", "Anna", "alte", "neue"), (2, "¶0", "insert", "Ben", None, "ganz "),
        (3, "¶1", "delete", "Anna", "steht ", None), (4, "¶1", "format", "Ben", None, "fett")]
    assert got[0]["date"] == "2026-01-02T10:00" and "bold set" in got[3]["what"] and "italic removed" in got[3]["what"]
    yes, no = settle(data, "accept"), settle(data, "reject")
    assert texts(yes) == ["Der neue Weg ganz bergauf.", "Hier fett"] and texts(no) == ["Der alte Weg bergauf.", "Hier steht fett"]
    assert ("fett", "b") in looks(yes, 1) and ("fett", "i") in looks(no, 1)
    for x in (yes, no):
        assert not listed(x) and not any(t in xml(x) for t in NO_CHANGES)
    one = settle(data, "reject", [1])
    assert texts(one)[0] == "Der alte Weg ganz bergauf." and len(listed(one)) == 3
    ben = wordreview.review(data, "accept", None, True, "ben")[0]
    assert {c["author"] for c in listed(ben)} == {"Anna"}
    for bad, match in ((dict(ids=[9]), "does not exist"), (dict(), "either"), (dict(everything=True, author="Zoe"), "Authors: Anna, Ben"),
                       (dict(ids=[1], everything=True), "either")):
        with pytest.raises(office.EditError, match=match):
            wordreview.review(data, "accept", **bad)
    with pytest.raises(office.EditError, match="no tracked"):
        settle(build(), "accept")


def test_paragraph_breaks_and_nested():
    data = build([run("Eins."), mark("ins") + tc("ins", run("Neu.")), run("Zwei."),
                  mark("del") + tc("del", gone("Weg.")), run("Drei "), mark("del") + run("a"), run("b")])
    assert texts(settle(data, "accept")) == ["Eins.", "Neu.", "Zwei.", "Drei ", "ab"]
    assert texts(settle(data, "reject")) == ["Eins.", "Zwei.", "Weg.", "Drei ", "a", "b"]
    assert "whole paragraph" in listed(data)[0]["what"]
    # Ben deletes a part of what Anna inserted
    nested = build([run("x ") + tc("ins", run("gut ") + tc("del", gone("sehr "), "Ben") + run("neu")) + run(" y")])
    c = listed(nested)
    assert [(k["type"], k["author"]) for k in c] == [("insert", "Anna"), ("delete", "Ben")] and c[0]["new"] == "gut neu"
    assert texts(settle(nested, "accept")) == ["x gut neu y"] and texts(settle(nested, "reject")) == ["x  y"]
    ben_no = settle(nested, "reject", [2])
    assert texts(ben_no) == ["x gut sehr neu y"] and len(listed(ben_no)) == 1
    anna_yes = settle(nested, "accept", [1])
    assert texts(anna_yes) == ["x gut neu y"] and listed(anna_yes)[0]["old"] == "sehr "


def test_moves_and_paragraph_format_and_rows():
    rng = '<w:%sRange%s w:id="%d"%s/>'
    a = rng % ("moveFrom", "Start", 1, ' w:name="m1" w:author="A" w:date="2026-01-02T10:00:00Z"') + tc("moveFrom", run("Block ")) \
        + rng % ("moveFrom", "End", 1, "")
    b = rng % ("moveTo", "Start", 2, ' w:name="m1" w:author="A" w:date="2026-01-02T10:00:00Z"') + tc("moveTo", run("Block ")) \
        + rng % ("moveTo", "End", 2, "")
    ppr = ('<w:pPr><w:jc w:val="center"/><w:pPrChange w:id="6" w:author="A" w:date="2026-01-02T10:00:00Z"><w:pPr><w:jc '
           'w:val="right"/></w:pPr></w:pPrChange></w:pPr>')
    data = build([a + run("eins"), b + run("zwei"), ppr + run("Mitte")])
    got = listed(data)
    assert got[0]["type"] == "move" and got[0]["what"] == "from ¶0 to ¶1" and got[1]["what"] == "paragraph: alignment: center"
    yes, no = settle(data, "accept"), settle(data, "reject")
    assert texts(yes) == ["eins", "Block zwei", "Mitte"] and texts(no) == ["Block eins", "zwei", "Mitte"]
    assert 'w:val="center"' in xml(yes) and 'w:val="right"' in xml(no) and "Range" not in xml(yes) + xml(no)
    d = docx.Document(io.BytesIO(build([run("vor")])))
    t = d.add_table(2, 1)
    t.cell(0, 0).text, t.cell(1, 0).text = "bleibt", "neu"
    t.rows[1]._tr.get_or_add_trPr().append(parse_xml('<w:ins %s w:id="3" w:author="A" w:date="2026-01-02T10:00:00Z"/>' % nsdecls("w")))
    buf = io.BytesIO()
    d.save(buf)
    assert listed(buf.getvalue())[0]["what"] == "row inserted"
    assert "neu" in texts(settle(buf.getvalue(), "accept")) and "neu" not in texts(settle(buf.getvalue(), "reject"))


@pytest.mark.parametrize("ops", [
    [dict(op="footnote_insert", paragraph=0, after="ohne Note.", text="Ganz *neu*.")],
    [dict(op="footnote_delete", footnote=2)],
    [dict(op="footnote_replace", footnote=2, find="S. 616", replace="S. 700"), dict(op="format", footnote=1, find="Bäche", format={"bold": True})],
    [dict(op="delete_paragraph", paragraph=1)],
    [dict(op="insert_after", paragraph=2, text="Ein *neuer* Absatz."), dict(op="replace", paragraph=1, find="Tal.[^1] Dann", replace="See.[^1] Nun")],
    [dict(op="format", paragraph=1, find="sehr", format={"italic": False, "highlight": "yellow"})],
])
def test_own_tracked_edits_can_be_undone_or_accepted(ops):
    data = build()
    tracked = office.word_edit(data, ops, "tracked", "Anna")[0]
    assert listed(tracked) and {c["author"] for c in listed(tracked)} == {"Anna"}
    no, yes = settle(tracked, "reject"), settle(tracked, "accept")
    assert texts(no) == texts(data) and notes(no) == notes(data)
    for i in range(len(PARAS)):
        assert looks(no, i) == looks(data, i)
    for x in (no, yes):
        assert not listed(x) and not any(t in xml(x) + xml(x, "word/footnotes.xml") for t in NO_CHANGES)
        ids = [r.get(W + "id") for r in docx.Document(io.BytesIO(x)).element.body.iter(W + "footnoteReference")]
        assert xml(x, "word/footnotes.xml").count("<w:footnote ") == len(ids) + 2        # no orphans
    if ops[0]["op"] != "delete_paragraph":
        assert texts(yes) == texts(office.word_edit(data, ops, "direct", "Anna")[0])
        assert notes(yes) == notes(office.word_edit(data, ops, "direct", "Anna")[0])


def test_footnote_changes_are_one_item_and_shift_is_reported():
    tracked = edit(build(), "tracked", op="footnote_delete", footnote=1)
    got = listed(tracked)
    assert len(got) == 1 and "with footnote 1: Meier" in got[0]["what"]
    info = {}
    wordreview.review(tracked, "accept", [1], info=info)
    assert info["check_references"]["places"] and info["changes_left"] == 0


def test_long_lists_continue(monkeypatch):
    data = build([run("a ") + tc("ins", run("Wort%d" % i)) for i in range(30)])
    monkeypatch.setattr(office, "MAX_TEXT", 1500)
    res = office.word_read(data, review_start=1)
    ids = [c["id"] for c in res["tracked_changes"]]
    while "more_tracked_changes" in res:
        res = office.word_read(data, review_start=int(res["more_tracked_changes"].split("=")[1].strip(".")))
        ids += [c["id"] for c in res["tracked_changes"]]
    assert ids == list(range(1, 31)) and res["tracked_changes_total"] == 30


# --------------------------------------------------------------------------- comments

def comment(data, *wishes):
    return office.word_comment(data, list(wishes), "Anna Muster", "AM")[0]


def shown(data):
    return office.word_read(data, review_start=1).get("comments", [])


def test_comment_threads():
    data = comment(build(), {"paragraph": 1, "anchor": "Tal.[^1] Dann", "text": "Welches Tal?"}, {"paragraph": 0, "text": "Ok"},
                   {"footnote": 2, "anchor": "Mühlen", "text": "Titel prüfen"})
    got = shown(data)
    assert [(c["where"], c["anchor"], c["text"]) for c in got] == [
        ("¶0", "Einleitung ohne Note.", "Ok"), ("¶1", "Tal.[^1] Dann", "Welches Tal?"), ("¶1", "[^2]", "«Mühlen»: Titel prüfen")]
    tal = got[1]["id"]
    data = comment(data, {"op": "reply", "id": tal, "text": "Das Emmental."}, {"op": "resolve", "id": got[0]["id"]})
    data = comment(data, {"op": "reply", "id": tal, "text": "Danke."})
    got = shown(data)
    assert [r["text"] for r in got[1]["replies"]] == ["Das Emmental.", "Danke."] and got[0]["resolved"] and "resolved" not in got[1]
    assert texts(data) == texts(build()) and notes(data) == notes(build())
    names = zipfile.ZipFile(io.BytesIO(data)).namelist()
    assert "word/commentsExtended.xml" in names and "commentsExtended+xml" in part(data, "[Content_Types].xml")
    # answering an answer stays in the thread
    data = comment(data, {"op": "reply", "id": got[1]["replies"][0]["id"], "text": "Drei"}, {"op": "reopen", "id": got[0]["id"]})
    assert len(shown(data)[1]["replies"]) == 3 and "resolved" not in shown(data)[0]
    less = comment(data, {"op": "delete", "id": got[1]["replies"][0]["id"]})
    assert [r["text"] for r in shown(less)[1]["replies"]] == ["Danke.", "Drei"]
    none = comment(data, *[{"op": "delete", "id": c["id"]} for c in shown(data)])
    assert not shown(none) and "comment" not in xml(none) + xml(none, "word/footnotes.xml")
    assert "commentEx " not in xml(none, "word/commentsExtended.xml") and texts(none) == texts(build())
    for bad, match in (({"op": "reply", "id": 99, "text": "x"}, "does not exist"), ({"op": "reply", "id": tal, "text": ""}, "empty"),
                       ({"op": "resolve"}, "needed"), ({"op": "delete", "id": tal, "text": "", "x": 1}, None),
                       ({"paragraph": 99, "text": "x"}, "does not exist"), ({"paragraph": 1, "anchor": "zzz", "text": "x"}, "not found")):
        if match:
            with pytest.raises(office.EditError, match=match):
                comment(data, bad)


def test_rejecting_an_insertion_removes_its_comment():
    data = build([run("a ") + tc("ins", run("b ") + run("c")) + run(" d")])
    d = docx.Document(io.BytesIO(data))
    ins = d.element.body.find(".//" + W + "ins")
    cid = str(d.comments.add_comment(text="weg?", author="A", initials="A").comment_id)
    for x in ('<w:commentRangeStart %s w:id="%s"/>', '<w:commentRangeEnd %s w:id="%s"/>', '<w:r %s><w:commentReference w:id="%s"/></w:r>'):
        ins.append(parse_xml(x % (nsdecls("w"), cid)))
    buf = io.BytesIO()
    d.save(buf)
    assert len(shown(buf.getvalue())) == 1
    no = settle(buf.getvalue(), "reject")
    assert not shown(no) and texts(no) == ["a  d"] and len(shown(settle(buf.getvalue(), "accept"))) == 1


# --------------------------------------------------------------------------- find and replace

def everywhere(data, find, replace, mode="direct", **k):
    _, pre = wordreview.replace_everywhere(data, "v1", find, replace, mode, "Anna", **k)
    return pre, lambda **extra: wordreview.replace_everywhere(data, "v1", find, replace, mode, "Anna",
                                                              **{**k, "preview_id": pre["preview_id"], **extra})


@pytest.mark.parametrize("mode", ["direct", "tracked"])
def test_replace_everywhere(mode):
    data = build()
    pre, go = everywhere(data, "Huber", "Hubacher", mode)
    assert [(h["n"], h["where"]) for h in pre["hits"]] == [(1, "¶1"), (2, "footnote 2"), (3, "footnote 3")]
    assert "»Huber«" in pre["hits"][0]["snippet"]
    new, res = go()
    assert res["replaced"] == 3 and "so Hubacher.[^2]" in texts(new)[1] and ("Hubacher", "i") in looks(new, footnote=2)
    assert "Huber" not in "".join(texts(new) + notes(new))
    some, res = go(only=[1, 3])
    assert res["replaced"] == 2 and "Huber, Mühlen" in notes(some)[1] and "Hubacher" in notes(some)[2]
    if mode == "tracked":
        assert texts(settle(new, "reject")) == texts(data) and notes(settle(new, "reject")) == notes(data)


def test_replace_everywhere_options_and_guards():
    data = build()
    assert everywhere(data, "die", "eine")[0]["matches"] == 1
    assert everywhere(data, "DIE", "eine", match_case=False)[0]["matches"] == 1
    assert everywhere(data, "Note", "N", whole_word=True)[0]["matches"] == 1
    assert everywhere(data, "S.", "p.", where="text")[0]["matches"] == 0
    pre, go = everywhere(data, "Anm.", "Fn.", where="footnotes")
    assert pre["matches"] == 3
    new, _ = go()
    assert "Anm." in texts(new)[1] and "Anm." not in "".join(notes(new))
    # several hits in one paragraph, bracket-free regex characters, markup
    many = build([run("a.a.a. a.a", I)], None)
    new, res = everywhere(many, "a.", "*b* ")[1]()
    assert res["replaced"] == 4 and texts(new) == ["b b b  b a"]
    # what cannot be changed is shown and skipped
    mixed = build([run("Wort ") + tc("ins", run("Wort")) + run(" Wo") + ref(1) + run("rt")], {1: run(" x")})
    pre, go = everywhere(mixed, "Wort", "Ort")
    assert pre["matches"] == 3 and [("skipped" in h) for h in pre["hits"]] == [False, True, True]
    new, res = go()
    assert res["replaced"] == 1 and res["skipped"] == [2, 3] and texts(new) == ["Ort Wort Wo[^1]rt"]
    for k, match in (({"preview_id": "falsch"}, "does not belong"), ({"only": [7]}, "hit numbers"), ({"only": []}, "hit numbers")):
        with pytest.raises(office.EditError, match=match):
            go(**k)
    with pytest.raises(office.EditError, match="does not belong"):       # the file changed since the preview
        wordreview.replace_everywhere(mixed, "v2", "Wort", "Ort", "direct", "A", preview_id=pre["preview_id"])
    with pytest.raises(office.EditError, match="same"):
        everywhere(data, "Huber", "Huber")


def test_tools(live):  # noqa: F811
    base, _, fake, audit, _ = live
    p = "Dummy/R.docx"
    fake.files[p] = build(PARAS + [run("Der ") + tc("del", gone("alte")) + tc("ins", run("neue")) + run(" Weg.")], NOTES)
    fake.etag[p] = "e1"
    token = connect(base)
    res, _ = call(base, token, "read_file", path=p)
    v = res["version"]
    assert res["tracked_changes"][0]["old"] == "alte"
    pre, raw = call(base, token, "replace_in_word", path=p, version=v, find="Huber", replace="Frei", mode="direct")
    assert not raw["isError"] and pre["matches"] == 3 and fake.etag[p] == "e1"            # only a preview
    out, raw = call(base, token, "replace_in_word", path=p, version=v, find="Huber", replace="Frei", mode="direct",
                    preview_id=pre["preview_id"])
    assert not raw["isError"] and out["replaced"] == 3 and fake.etag[p] == "e2"
    _, raw = call(base, token, "review_changes", path=p, version=v, action="accept", all=True)
    assert raw["isError"]                                                                  # old version
    out, raw = call(base, token, "review_changes", path=p, version=out["version"], action="accept", all=True)
    assert not raw["isError"] and texts(fake.files[p])[-1] == "Der neue Weg."
    out, raw = call(base, token, "comment_word", path=p, version=out["version"], comments=[{"paragraph": 0, "text": "Gut"}])
    assert not raw["isError"]
    assert "Huber" not in open(audit.path).read() and "alte" not in open(audit.path).read()
