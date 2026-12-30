"""Paragraph operations, formatting view, comparison, reference check, versions, copies, PDF, links (invented text)."""

from __future__ import annotations

import hashlib
import io
import re

import pytest

from test_connector import W, call, connect, http, live, texts  # noqa: F401
import docx
import office
import wordreview
import wordstruct
from docx.oxml.ns import qn

from test_wordedit import I, PARAS, build, looks, notes, part, ref, run
from test_wordreview import listed, settle


def do(data, mode="direct", info=None, **e):
    return office.word_edit(data, [e], mode, "Anna", info)[0]


def ppr(data, i):
    return office._word_paragraphs(docx.Document(io.BytesIO(data)))[i].find(W + "pPr")


# --------------------------------------------------------------------------- paragraph format

def test_format_paragraph():
    data = build()
    new = do(data, op="format_paragraph", paragraph=1, style="Heading 2",
             layout={"align": "justify", "left_cm": 1, "first_line_cm": -0.5, "space_after_pt": 6, "line_spacing": 1.5,
                     "keep_with_next": True})
    p = ppr(new, 1)
    assert [k.tag.split("}")[1] for k in p] == ["pStyle", "keepNext", "spacing", "ind", "jc"]
    assert p.find(W + "pStyle").get(W + "val") == "Heading2" and p.find(W + "jc").get(W + "val") == "both"
    assert p.find(W + "ind").get(W + "hanging") == "284" and p.find(W + "ind").get(W + "left") == "567"
    assert p.find(W + "spacing").get(W + "line") == "360" and p.find(W + "spacing").get(W + "after") == "120"
    assert texts(new) == texts(data) and looks(new, 1) == looks(data, 1) and notes(new) == notes(data)
    assert "Heading 2" in office.word_read(new)["text"]
    tracked = do(data, "tracked", op="format_paragraph", paragraph=1, layout={"align": "center"})
    assert "alignment: center" in listed(tracked)[0]["what"]
    assert ppr(settle(tracked, "reject"), 1) is None or ppr(settle(tracked, "reject"), 1).find(W + "jc") is None
    assert ppr(settle(tracked, "accept"), 1).find(W + "jc").get(W + "val") == "center"
    for bad in ({}, {"layout": {"align": "middle"}}, {"layout": {"left_cm": "1"}}, {"layout": {"line_spacing": 0}},
                {"layout": {"color": 1}}, {"style": "Gibt es nicht"}):
        with pytest.raises(office.EditError, match="Nothing was saved"):
            do(data, op="format_paragraph", paragraph=1, **bad)


# --------------------------------------------------------------------------- move, split, merge

def test_move_takes_footnotes_along():
    data, info = build(), {}
    new = do(data, info=info, op="move_paragraph", paragraph=2, to=0)
    assert texts(new)[1] == "Am Ende steht das Zeichen.[^1]" and "Tal.[^2]" in texts(new)[2]
    assert [n.split("] ")[1] for n in notes(new)] == [notes(data)[i].split("] ")[1] for i in (2, 0, 1)]
    assert info["check_references"]["places"]
    two = do(data, op="move_paragraph", paragraph=0, through=1, to=3)
    assert [t[:5] for t in texts(two)] == ["Am En", "Kein ", "Einle", "Der B"]
    top = do(data, op="move_paragraph", paragraph=3, to=0, side="before")
    assert texts(top)[0] == PARAS[3].split(">")[-3].split("<")[0] and len(texts(top)) == 4
    # several edits use the numbers of read_file
    both = office.word_edit(data, [dict(op="move_paragraph", paragraph=0, to=3), dict(op="replace", paragraph=0, find="ohne", replace="mit")],
                            "direct", "A")[0]
    assert texts(both)[3] == "Einleitung mit Note."
    for bad, match in ((dict(paragraph=0, through=2, to=1), "inside"), (dict(paragraph=2, through=1, to=3), "later"),
                       (dict(paragraph=0, to=9), "does not exist"), (dict(paragraph=0), "does not exist")):
        with pytest.raises(office.EditError, match=match):
            do(data, op="move_paragraph", **bad)


def test_move_refuses_to_tear_ranges():
    data = build(['<w:bookmarkStart w:id="1" w:name="x"/>' + run("a"), run("b") + '<w:bookmarkEnd w:id="1"/>', run("c")])
    with pytest.raises(office.EditError, match="bookmark"):
        do(data, op="move_paragraph", paragraph=0, to=2)
    assert texts(do(data, op="move_paragraph", paragraph=0, through=1, to=2)) == ["c", "a", "b"]


def test_move_tracked():
    data = build([run("eins"), run("zw") + run("ei", I), run("drei"), run("vier") + ref(3)], {3: run(" n")})
    new = do(data, "tracked", op="move_paragraph", paragraph=0, through=1, to=2)
    got = listed(new)
    assert len(got) == 1 and got[0]["type"] == "move" and "eins" in got[0]["new"]
    yes, no = settle(new, "accept"), settle(new, "reject")
    assert texts(yes) == ["drei", "eins", "zwei", "vier[^1]"] and texts(no) == texts(data)
    assert ("ei", "i") in looks(yes, 2) and "move" not in part(yes, "word/document.xml") + part(no, "word/document.xml")
    with pytest.raises(office.EditError, match="direct"):
        do(data, "tracked", op="move_paragraph", paragraph=3, to=0)


@pytest.mark.parametrize("mode", ["direct", "tracked"])
def test_split_and_merge(mode):
    data = build()
    new = do(data, mode, op="split_paragraph", paragraph=1, after="ins Tal.[^1]")
    yes = settle(new, "accept") if mode == "tracked" else new
    assert texts(yes)[1:3] == ["Der Bach fliesst sehr langsam ins Tal.[^1]", texts(data)[1].split("[^1] ")[1]]
    assert notes(yes) == notes(data) and ("sehr langsam", "i") in looks(yes, 1)
    if mode == "tracked":
        assert texts(settle(new, "reject")) == texts(data)
    one = do(data, mode, op="merge_paragraphs", paragraph=1)
    yes = settle(one, "accept") if mode == "tracked" else one
    assert texts(yes)[1] == texts(data)[1] + " " + texts(data)[2] and len(texts(yes)) == 3 and notes(yes) == notes(data)
    if mode == "tracked":
        assert texts(settle(one, "reject")) == texts(data)
    for bad in (dict(op="split_paragraph", paragraph=0, after="ohne Note."), dict(op="split_paragraph", paragraph=0, after="gibt es nicht"),
                dict(op="merge_paragraphs", paragraph=3)):
        with pytest.raises(office.EditError):
            do(data, mode, **bad)


# --------------------------------------------------------------------------- formatting view

def test_formatting_view():
    data = do(build([run("Der ") + run("Bach ", I) + run("a*b") + run(" klein", "<w:rPr><w:smallCaps/></w:rPr>") + ref(3)],
                    {3: run(" ") + run("Huber", I) + run(", S. 1")}),
              op="format_paragraph", paragraph=0, layout={"align": "center", "left_cm": 2})
    res = office.word_read(data, formatting=True)
    assert "Der *Bach* a\\*b klein[^1]" in res["text"] and "centered" in res["text"] and "left indent 2 cm" in res["text"]
    assert "small caps: «klein»" in res["text"] and res["footnotes"] == "[^1] *Huber*, S. 1"
    assert "*Bach*" not in office.word_read(data)["text"]


# --------------------------------------------------------------------------- comparison

def test_compare():
    old = build()
    assert wordstruct.compare(old, old)["differences"] == 0
    new = office.word_edit(old, [
        dict(op="replace", paragraph=1, find="langsam", replace="rasch"), dict(op="insert_after", paragraph=0, text="Ganz neu hier."),
        dict(op="delete_paragraph", paragraph=3), dict(op="format", paragraph=2, find="Ende", format={"bold": True}),
        dict(op="footnote_replace", footnote=2, find="S. 616", replace="S. 700"),
        dict(op="footnote_insert", paragraph=0, after="ohne Note.", text="Dazugekommen.")], "direct", "A")[0]
    got = {(d["where"], d["type"]): d["text"] for d in wordstruct.compare(old, new)["list"]}
    assert "[-langsam-]{+rasch+}" in got["¶2 (old: ¶1)", "changed"] and got["¶1", "new"] == "Ganz neu hier."
    assert ("¶3 (old)", "removed") in got and "**" in got["¶3", "formatting"] and got["footnote 1", "new"] == "Dazugekommen."
    assert "[-616-]{+700+}" in got["footnote 3 (old: footnote 2)", "changed"] and len(got) == 7     # shifted notes are not listed
    centred = do(old, op="format_paragraph", paragraph=0, layout={"align": "center"})
    assert wordstruct.compare(old, centred)["list"] == [
        {"where": "¶0", "type": "formatting", "text": "paragraph: Normal -> Normal, centered"}]


# --------------------------------------------------------------------------- references

def test_check_references():
    data = build([run("Text ") + ref(i) for i in range(1, 9)] + [run("So auch Huber (Anm. 1) und Frei (Anm. 99).")], {
        1: run(" Anna Huber/Karl von Meier, Bäche, Bern 2020, S. 5."),
        2: run(" Huber/von Meier (Anm. 1), S. 9; Peter Frei, Seen, Basel 2019, S. 3."),
        3: run(" Frei (Anm. 1), S. 4."),                      # wrong: it is footnote 2
        4: run(" Huber (Anm. 2), S. 4."),                     # only a short reference there
        5: run(" Frei (Anm. 6), S. 4."),                      # points forward
        6: run(" Vgl. Frei, a. a. O., S. 7; Eva Sand, Dünen, Chur 2001, S. 241 Fn. 6."),   # not in the note before: 5 names Frei
        7: run(" Ebenda, S. 8."),                             # the one before cites two works
        8: run(" Lang, a. a. O., S. 1; Bericht XY-Z (Anm. 6).")})
    res = wordstruct.check_references(data)
    wrong = {(x["where"], x["reference"]): x for x in res["wrong"]}
    assert set(wrong) == {("footnote 3", "Frei (Anm. 1)"), ("footnote 4", "Huber (Anm. 2)"), ("footnote 5", "Frei (Anm. 6)"),
                          ("footnote 8", "Lang, a. a. O."), ("¶8", "Frei (Anm. 99)")}
    assert "footnote 2" in wrong["footnote 3", "Frei (Anm. 1)"]["hint"] and "footnote 1" in wrong["footnote 4", "Huber (Anm. 2)"]["hint"]
    assert [x["where"] for x in res["please_check"]] == ["footnote 7", "footnote 8"]
    assert res["correct"] == 3 and res["checked"] == 10
    assert wordstruct.check_references(build([run("Nichts.")], None))["checked"] == 0


# --------------------------------------------------------------------------- the tools

def test_tools(live):  # noqa: F811
    base, _, fake, audit, _ = live
    p, first = "Dummy/R.docx", build()
    fake.files[p], fake.etag[p] = first, "e1"
    token = connect(base)

    def ok(name, **a):
        res, raw = call(base, token, name, **a)
        assert not raw["isError"], res
        return res

    def no(name, **a):
        res, raw = call(base, token, name, **a)
        assert raw["isError"]
        return res

    v = ok("read_file", path=p, formatting=True)["version"]
    v2 = ok("edit_word", path=p, version=v, mode="direct", edits=[{"op": "move_paragraph", "paragraph": 2, "to": 0}])["version"]
    assert ok("check_references", path=p)["checked"] >= 1
    vs = ok("list_versions", path=p)
    assert vs["version"] == v2 and [x["version_id"] for x in vs["versions"]] == ["2.0", "1.0"] and vs["versions"][0]["current"]
    assert ok("compare_word", path=p, version_id="1.0")["differences"] > 0
    no("compare_word", path=p), no("compare_word", path=p, version_id="7.0"), no("compare_word", path=p, version_id="2.0")
    no("restore_version", path=p, version_id="1.0", version=v)                       # old 'version'
    assert fake.files[p] != first
    v3 = ok("restore_version", path=p, version_id="1.0", version=v2)["version"]
    assert fake.files[p] == first and len(ok("list_versions", path=p)["versions"]) == 3
    # copy
    ok("copy_file", path=p, new_path="Dummy/Kopie.docx")
    assert fake.files["Dummy/Kopie.docx"] == first
    assert ok("compare_word", path=p, old_path="Dummy/Kopie.docx")["differences"] == 0
    no("copy_file", path=p, new_path="Dummy/Kopie.docx"), no("copy_file", path=p, new_path="Dummy/Kopie.pdf")
    # names with "?" look like on the user's computer
    ok("copy_file", path=p, new_path="Dummy/Was?.docx")
    shown = [ok("copy_file", path="Dummy/Was?.docx", new_path="Dummy/Wer?.docx"), ok("word_to_pdf", path="Dummy/Wer?.docx"),
             ok("compare_word", path="Dummy/Was?.docx", old_path="Dummy/Wer?.docx")]
    assert "Was?" in str(shown) and "&#" not in str(shown)
    # PDF
    assert ok("word_to_pdf", path=p)["created"] == "Dummy/R.pdf" and fake.files["Dummy/R.pdf"].startswith(b"%PDF")
    no("word_to_pdf", path=p), no("word_to_pdf", path="Dummy/Notizen.md")
    _, raw = call(base, token, "pdf_page_images", path=p, pages=[1])
    assert any(c["type"] == "image" for c in raw["content"])
    # overwrite: only with the present version
    data = b"%PDF-1.4 neu"
    sha, n = hashlib.sha256(data).hexdigest(), len(data)
    target = "Dummy/R.pdf"
    no("create_upload_link", path=target, size_bytes=n, sha256=sha)
    no("create_upload_link", path=target, size_bytes=n, sha256=sha, replace_version="000000000000")
    pv = ok("list_versions", path=target)["version"]
    link = ok("create_upload_link", path=target, size_bytes=n, sha256=sha, replace_version=pv)["upload_url"]
    stale = ok("create_upload_link", path=target, size_bytes=n, sha256=sha, replace_version=pv)["upload_url"]
    assert http("PUT", link, data)[0] == 201 and fake.files[target] == data
    fake.files[target] = b"%PDF-1.4 anders"
    assert http("PUT", stale, data)[0] == 409 and fake.files[target] == b"%PDF-1.4 anders"
    # download link: once, only for downloading
    res = ok("create_download_link", path=p)
    url = res["download_url"]
    assert http("PUT", url.replace("/download/", "/upload/"), b"x")[0] == 404
    status, headers, body = http("GET", url)[:3]
    assert status == 200 and body == first and "attachment" in headers["Content-Disposition"]
    assert http("GET", url)[0] == 404 and http("GET", base + "/download/" + "a" * 43)[0] == 404
    assert http("GET", link.replace("/upload/", "/download/"))[0] == 404
    no("create_download_link", path="Dummy")
    log = open(audit.path).read()
    assert "download_link" in log and url.rsplit("/", 1)[1] not in log and "Bach" not in log and v3
