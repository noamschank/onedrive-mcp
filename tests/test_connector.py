"""Local tests: document editing, login flow and tools against an in-memory fake OneDrive.

Run: uv run --python 3.13 --with-requirements requirements.txt --with pytest pytest -q tests
"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import sys
import urllib.request
from urllib.parse import parse_qs, urlencode, urlparse

import pytest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "app"))

import docx  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

import office  # noqa: E402
import server  # noqa: E402
import tools as tools_mod  # noqa: E402
import wordedit  # noqa: E402
from graph import GraphError, clean_path, item_url  # noqa: E402

W = office.W


# --------------------------------------------------------------------------- fixtures

def make_docx() -> bytes:
    d = docx.Document()
    d.add_heading("Titel", level=1)
    p = d.add_paragraph("Der Vertrag ist ")
    p.add_run("nichtig").bold = True
    p.add_run(" nach Art. 20 OR.")
    # a footnote mark in the middle of the next paragraph (a barrier)
    p2 = d.add_paragraph("Erster Teil")
    r = OxmlElement("w:r")
    ref = OxmlElement("w:footnoteReference")
    ref.set(qn("w:id"), "1")
    r.append(ref)
    p2._p.append(r)
    p2.add_run(" zweiter Teil.")
    d.add_paragraph("Letzter Absatz.")
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


def body_xml(data: bytes) -> str:
    from lxml import etree
    return etree.tostring(docx.Document(io.BytesIO(data)).element.body, encoding="unicode")


def texts(data: bytes) -> list:
    d = docx.Document(io.BytesIO(data))
    return [office._para_text(p, wordedit.labels(d)) for p in office._word_paragraphs(d)]


# --------------------------------------------------------------------------- paths

def test_clean_path_refuses_escape():
    assert clean_path("/A/b.docx/") == "A/b.docx"
    assert clean_path("") == ""
    for bad in ("../x", "a/../b", "a//b", "a/./b", "x:y", 'a"b'):
        with pytest.raises(ValueError):
            clean_path(bad)
    assert item_url("Ordner/Übung #1.docx") == "/me/drive/special/approot:/Ordner/%C3%9Cbung%20%231.docx:"
    assert item_url("") == "/me/drive/special/approot"


# --------------------------------------------------------------------------- Word

def test_word_read_numbers_paragraphs():
    res = office.word_read(make_docx())
    assert "¶0 (Heading 1) Titel" in res["text"]
    assert "¶1 Der Vertrag ist nichtig nach Art. 20 OR." in res["text"]
    assert "[^1]" in res["text"]


def test_direct_replace_across_runs_keeps_rest():
    new, done = office.word_edit(make_docx(), [
        {"op": "replace", "paragraph": 1, "find": "ist nichtig nach", "replace": "ist anfechtbar nach"}], "direct", "AM")
    t = texts(new)
    assert t[1] == "Der Vertrag ist anfechtbar nach Art. 20 OR."
    assert "w:del" not in body_xml(new)


def test_tracked_replace_makes_revisions():
    new, _ = office.word_edit(make_docx(), [
        {"op": "replace", "paragraph": 1, "find": "nichtig", "replace": "anfechtbar"}], "tracked", "Noam")
    xml = body_xml(new)
    assert "<w:del " in xml and "<w:ins " in xml and "w:delText" in xml and 'w:author="Noam"' in xml
    # the deleted run kept its bold formatting, and the inserted one got it too
    d = docx.Document(io.BytesIO(new))
    p = office._word_paragraphs(d)[1]
    ins_run = p.find(W + "ins").find(W + "r")
    assert ins_run.find(W + "rPr").find(W + "b") is not None
    # reading shows the accepted text and flags the change
    res = office.word_read(new)
    assert "Der Vertrag ist anfechtbar nach" in res["text"] and "has tracked changes" in res["text"]


def test_replace_across_footnote_is_refused():
    with pytest.raises(office.EditError, match="footnote"):
        office.word_edit(make_docx(), [{"op": "replace", "paragraph": 2, "find": "Teil zweiter", "replace": "x"}],
                         "direct", "AM")
    # text before the footnote mark is fine, and the mark survives
    new, _ = office.word_edit(make_docx(), [{"op": "replace", "paragraph": 2, "find": "Erster", "replace": "Ers."}],
                              "direct", "AM")
    assert texts(new)[2] == "Ers. Teil[^1] zweiter Teil."


def test_not_found_and_ambiguous():
    with pytest.raises(office.EditError, match="not found"):
        office.word_edit(make_docx(), [{"op": "replace", "paragraph": 1, "find": "xyz", "replace": "a"}], "direct", "N")
    with pytest.raises(office.EditError, match="2 times"):
        office.word_edit(make_docx(), [{"op": "replace", "paragraph": 2, "find": "Teil", "replace": "a"}], "direct", "N")
    with pytest.raises(office.EditError, match="mode"):
        office.word_edit(make_docx(), [{"op": "delete_paragraph", "paragraph": 3}], "", "N")


def test_insert_and_delete():
    edits = [{"op": "insert_after", "paragraph": 1, "text": "Neu."},
             {"op": "delete_paragraph", "paragraph": 3}]
    new, _ = office.word_edit(make_docx(), edits, "direct", "N")
    assert texts(new) == ["Titel", "Der Vertrag ist nichtig nach Art. 20 OR.", "Neu.",
                          "Erster Teil[^1] zweiter Teil."]
    new, _ = office.word_edit(make_docx(), edits, "tracked", "N")
    xml = body_xml(new)
    assert xml.count("<w:ins ") >= 2 and "Letzter Absatz." in xml and "w:delText" in xml
    # deleting a paragraph with a footnote directly is refused; tracked is fine
    with pytest.raises(office.EditError, match="footnotes"):
        office.word_edit(make_docx(), [{"op": "delete_paragraph", "paragraph": 2}], "direct", "N")
    office.word_edit(make_docx(), [{"op": "delete_paragraph", "paragraph": 2}], "tracked", "N")


def test_insert_with_style_and_all_or_nothing():
    new, _ = office.word_edit(make_docx(), [{"op": "insert_before", "paragraph": 1, "text": "Abschnitt",
                                             "style": "Heading 2"}], "direct", "N")
    assert "¶1 (Heading 2) Abschnitt" in office.word_read(new)["text"]
    with pytest.raises(office.EditError, match="Edit 2"):
        office.word_edit(make_docx(), [{"op": "replace", "paragraph": 1, "find": "Vertrag", "replace": "V"},
                                       {"op": "replace", "paragraph": 99, "find": "a", "replace": "b"}], "direct", "N")


def test_comments():
    new, done = office.word_comment(make_docx(), [{"paragraph": 1, "anchor": "nichtig", "text": "Wirklich?"},
                                                  {"paragraph": 3, "text": "Kürzen"}], "Anna Muster", "AM")
    res = office.word_read(new)
    assert ("Anna Muster", "Wirklich?", "nichtig", "¶1") in [(c["author"], c["text"], c["anchor"], c["where"])
                                                            for c in res["comments"]]
    assert len(res["comments"]) == 2
    assert texts(new)[1] == "Der Vertrag ist nichtig nach Art. 20 OR."


def test_word_new():
    data = office.word_new("# Titel\nText\n- Punkt\n1. Eins")
    t = office.word_read(data)["text"]
    assert "(Heading 1) Titel" in t and "(List Bullet) Punkt" in t and "(List Number) Eins" in t


# --------------------------------------------------------------------------- PowerPoint, Excel, PDF, text

def test_pptx_roundtrip():
    from pptx import Presentation
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Grundrechte"
    s.placeholders[1].text = "Art. 8 BV Rechtsgleichheit"
    s.notes_slide.notes_text_frame.text = "Beispiel nennen"
    buf = io.BytesIO()
    prs.save(buf)
    res = office.pptx_read(buf.getvalue())
    assert "Grundrechte" in res["text"] and "[speaker notes] Beispiel nennen" in res["text"]
    new, _ = office.pptx_edit(buf.getvalue(), [{"slide": 1, "find": "Art. 8 BV", "replace": "Art. 9 BV"}])
    assert "Art. 9 BV Rechtsgleichheit" in office.pptx_read(new)["text"]
    with pytest.raises(office.EditError):
        office.pptx_edit(buf.getvalue(), [{"slide": 2, "find": "x", "replace": "y"}])


def test_xlsx_roundtrip_and_guard():
    data = office.xlsx_new([["Fach", "Note"], ["OR", 5.5]])
    res = office.xlsx_read(data)
    assert "2: OR | 5.5" in res["rows"]
    new, done = office.xlsx_edit(data, [{"cell": "B2", "value": 6}, {"cell": "B3", "value": "=AVERAGE(B2:B2)"}])
    assert "6" in office.xlsx_read(new)["rows"]
    assert "=AVERAGE" in office.xlsx_read(new, formulas=True)["rows"]
    # a workbook with a chart may not be edited
    buf = io.BytesIO()
    import zipfile
    with zipfile.ZipFile(io.BytesIO(data)) as zin, zipfile.ZipFile(buf, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("xl/charts/chart1.xml", "<c/>")
    with pytest.raises(office.EditError, match="charts"):
        office.xlsx_edit(buf.getvalue(), [{"cell": "A1", "value": 1}])


def test_pdf_text_and_images():
    import pymupdf
    doc = pymupdf.open()
    for i in range(3):
        doc.new_page().insert_text((72, 72), "Seite %d: Bundesgericht Erwägung" % (i + 1))
    data = doc.tobytes()
    res = office.pdf_text(data, 2, ocr="never")
    assert res["pages"] == 3 and res["shown"] == "2-3" and "Seite 2" in res["text"] and "Seite 1" not in res["text"]
    blocks, total = office.pdf_images(data, [1])
    assert total == 3 and blocks[0]["type"] == "image" and base64.b64decode(blocks[0]["data"])[:4] == b"\x89PNG"


def test_text_read():
    res = office.text_read(("a" * (office.MAX_TEXT + 5)).encode())
    assert "more" in res


# --------------------------------------------------------------------------- fake OneDrive + full HTTP flow

class FakeGraph:
    def __init__(self):
        self.files = {"Dummy/Test.docx": make_docx(), "Dummy/Notizen.md": "Hallo".encode()}
        self.folders = {"", "Dummy"}
        self.etag = {k: "e1" for k in self.files}
        self.external_change = False
        self.old = {}

    def connected(self):
        return True

    def _meta(self, p):
        if p in self.folders:
            return {"id": p, "name": p.rsplit("/", 1)[-1], "folder": {"childCount": 1}}
        if p not in self.files:
            raise GraphError(404, "itemNotFound", "nope")
        return {"id": p, "name": p.rsplit("/", 1)[-1], "size": len(self.files[p]), "eTag": self.etag[p],
                "file": {}, "lastModifiedDateTime": "2026-12-20T10:00:00Z"}

    def item(self, path):
        return self._meta(clean_path(path))

    def children(self, path):
        p = clean_path(path)
        names = {k for k in list(self.files) + list(self.folders) if k and k.rpartition("/")[0] == p}
        return [self._meta(n) for n in sorted(names)]

    def walk(self, path=""):
        for k in sorted(set(self.files) | (self.folders - {""})):
            if k.startswith(clean_path(path)):
                yield k, self._meta(k)

    def download(self, path, meta=None):
        p = clean_path(path)
        return self.files[p], self._meta(p)

    def upload(self, path, data, if_match=None, new=False):
        p = clean_path(path)
        if self.external_change:
            raise GraphError(412, "preconditionFailed", "changed")
        if new and p in self.files:
            raise GraphError(409, "nameAlreadyExists", "exists")
        if if_match and self.etag.get(p) != if_match:
            raise GraphError(412, "preconditionFailed", "changed")
        if p in self.files:
            self.old.setdefault(p, []).append(self.files[p])
        self.files[p] = data
        self.etag[p] = "e%d" % (int(self.etag.get(p, "e0")[1:]) + 1)
        return self._meta(p)

    def pdf(self, meta):
        import pymupdf
        d = pymupdf.open()
        d.new_page().insert_text((72, 72), "PDF of " + meta["name"])
        return d.tobytes()

    def versions(self, meta):
        old = self.old.get(meta["id"], [])
        return [{"id": "%d.0" % (len(old) + 1), "size": meta["size"]}] + [
            {"id": "%d.0" % (i + 1), "size": len(old[i]), "lastModifiedDateTime": "2026-12-01T10:00:00Z",
             "lastModifiedBy": {"user": {"displayName": "Anna"}}} for i in reversed(range(len(old)))]

    def version_content(self, meta, version_id):
        return self.old[meta["id"]][int(version_id.split(".")[0]) - 1]

    def create_folder(self, path):
        self.folders.add(clean_path(path))
        return {}

    def approot(self):
        return {"id": ""}

    def move(self, meta, new_path):
        src, dst = meta["id"], clean_path(new_path)
        if self.etag.get(src, meta.get("eTag")) != meta.get("eTag"):
            raise GraphError(412, "preconditionFailed", "changed")
        if src in self.folders:
            for k in [k for k in self.files if k.startswith(src + "/")]:
                self.files[dst + k[len(src):]] = self.files.pop(k)
                self.etag[dst + k[len(src):]] = self.etag.pop(k)
            self.folders.discard(src)
            self.folders.add(dst)
        else:
            self.files[dst] = self.files.pop(src)
            self.etag[dst] = self.etag.pop(src)
        return self._meta(dst)

    def delete(self, meta):
        if self.external_change:
            raise GraphError(412, "preconditionFailed", "changed")
        del self.files[meta["id"]]


@pytest.fixture()
def live(tmp_path):
    fake = FakeGraph()
    audit = tools_mod.AuditLog(str(tmp_path / "audit.log"), lambda m: None)
    t = tools_mod.Tools(fake, audit, "Anna Muster", "AM", links_dir=str(tmp_path / "links"))
    c = server.ConnectorServer(receive=lambda *a: t.receive_upload(*a), give=lambda *a: t.give_download(*a), name="OneDrive", instructions=tools_mod.instructions("Apps/Test"), tools=tools_mod.TOOLS,
                               call=t.call, state_path=str(tmp_path / "state.json"), port=0, bind="127.0.0.1",
                               passphrase="correct-horse-battery-staple", log=lambda m: None)
    c.start()
    base = "http://127.0.0.1:%d" % c.httpd.server_address[1]
    t.public_url = base
    yield base, c, fake, audit, tmp_path
    c.stop()


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *a, **k):
        return None


def http(method, url, data=None, headers=None, form=False):
    body = None
    h = dict(headers or {})
    if data is not None:
        body = data if isinstance(data, bytes) else urlencode(data).encode() if form else json.dumps(data).encode()
        h["Content-Type"] = "application/x-www-form-urlencoded" if form else "application/json"
    req = urllib.request.Request(url, data=body, method=method, headers=h)
    opener = urllib.request.build_opener(NoRedirect)
    try:
        r = opener.open(req)
        return r.status, r.headers, r.read()
    except urllib.error.HTTPError as e:
        return e.code, e.headers, e.read()


def connect(base, passphrase="correct-horse-battery-staple"):
    st, _, b = http("POST", base + "/register", {"redirect_uris": ["https://claude.ai/api/mcp/auth_callback"],
                                                 "token_endpoint_auth_method": "none"})
    cid = json.loads(b)["client_id"]
    verifier = "v" * 50
    challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
    st, _, page = http("GET", base + "/authorize?" + urlencode({
        "client_id": cid, "response_type": "code", "code_challenge": challenge, "code_challenge_method": "S256",
        "state": "s1", "redirect_uri": "https://claude.ai/api/mcp/auth_callback"}))
    req = page.decode().split('name="req" value="')[1].split('"')[0]
    st, h, _ = http("POST", base + "/login", {"req": req, "passphrase": passphrase}, form=True)
    if st != 302:
        return None
    code = parse_qs(urlparse(h["Location"]).query)["code"][0]
    st, _, b = http("POST", base + "/token", {"grant_type": "authorization_code", "code": code, "client_id": cid,
                                              "code_verifier": verifier}, form=True)
    return json.loads(b)["access_token"]


def rpc(base, token, method, params=None):
    st, _, b = http("POST", base + "/mcp", {"jsonrpc": "2.0", "id": 1, "method": method, "params": params or {}},
                    {"Authorization": "Bearer " + token})
    assert st == 200, b
    return json.loads(b)["result"]


def call(base, token, name, **args):
    res = rpc(base, token, "tools/call", {"name": name, "arguments": args})
    return json.loads(res["content"][0]["text"]), res


def test_mcp_requires_login(live):
    base = live[0]
    st, h, _ = http("POST", base + "/mcp", {"jsonrpc": "2.0", "id": 1, "method": "tools/list"})
    assert st == 401 and "resource_metadata" in h["WWW-Authenticate"]
    st, _, _ = http("GET", base + "/authorize", headers={"Host": "evil.example"})
    assert st == 421


def test_wrong_passphrase_locks_out(live):
    base, c = live[0], live[1]
    for _ in range(5):
        assert connect(base, "wrong") is None
    assert connect(base) is None  # locked even with the right one
    assert len(json.load(open(c.state.path))["failures"]) == 5  # survives a restart


def test_full_flow(live):
    base, c, fake, audit, _ = live
    token = connect(base)
    init = rpc(base, token, "initialize", {"protocolVersion": "2025-06-18"})
    assert "Direct change or tracked change?" in init["instructions"]
    names = {t["name"] for t in rpc(base, token, "tools/list")["tools"]}
    assert {"read_file", "edit_word", "comment_word", "create_file", "delete_file", "move_file"} <= names
    assert "delete_folder" not in names

    res, _ = call(base, token, "list_folder", path="Dummy")
    assert [i["name"] for i in res["items"]] == ["Notizen.md", "Test.docx"]
    res, _ = call(base, token, "search_files", query="test DUMMY")
    assert res["results"][0]["path"] == "Dummy/Test.docx"
    res, _ = call(base, token, "read_file", path="Dummy/Test.docx")
    assert "¶1 Der Vertrag" in res["text"]

    # edit_word without mode is refused by the tool itself
    version = res["version"]
    res, raw = call(base, token, "edit_word", path="Dummy/Test.docx", version=version,
                    edits=[{"op": "replace", "paragraph": 1, "find": "nichtig", "replace": "gültig"}])
    assert raw["isError"]
    res, raw = call(base, token, "edit_word", path="Dummy/Test.docx", mode="tracked", version=version,
                    edits=[{"op": "replace", "paragraph": 1, "find": "nichtig", "replace": "gültig"}])
    assert not raw["isError"] and res["mode"] == "tracked"
    assert "<w:ins " in body_xml(fake.files["Dummy/Test.docx"])

    # someone else changed the file meanwhile: nothing is overwritten
    fake.external_change = True
    res, raw = call(base, token, "comment_word", path="Dummy/Test.docx", version=res["version"], comments=[{"paragraph": 0, "text": "x"}])
    assert raw["isError"] and "changed since it was read" in res["error"]
    fake.external_change = False

    res, raw = call(base, token, "create_file", path="Dummy/Test.docx", content="x")
    assert raw["isError"] and "already exists" in res["error"]
    res, raw = call(base, token, "create_file", path="Dummy/Neu.docx", content="# Hallo\nText")
    assert not raw["isError"] and "Dummy/Neu.docx" in fake.files
    res, raw = call(base, token, "read_file", path="../secret.txt")
    assert raw["isError"]

    log = [e["tool"] + ":" + e["path"] for e in audit.tail(50)]
    assert "read_file:Dummy/Test.docx" in log and "edit_word:Dummy/Test.docx" in log
    assert "Vertrag" not in open(audit.path).read()  # never document contents
    assert oct(os.stat(audit.path).st_mode & 0o777) == "0o600"
    assert oct(os.stat(c.state.path).st_mode & 0o777) == "0o600"


# --------------------------------------------------------------------------- full-text search

import textindex  # noqa: E402


def make_pdf(pages, labels=None, scanned=()):
    import pymupdf
    doc = pymupdf.open()
    for i, text in enumerate(pages):
        page = doc.new_page()
        if i + 1 in scanned:  # an image and no text layer, like a scan
            pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 40, 40), 0)
            pix.clear_with(200)
            page.insert_image(pymupdf.Rect(72, 72, 300, 300), pixmap=pix)
        else:
            page.insert_textbox(pymupdf.Rect(72, 72, 520, 760), text, fontsize=11)
    if labels:
        doc.set_page_labels(labels)
    return doc.tobytes()


def test_find_folds_case_accents_and_hyphenation():
    units = [["page 1", textindex.clean("Die Lücke im Werk-\nvertragsrecht wird durch Analogie geschlossen.")],
             ["page 2", textindex.clean("Keine LUECKE, aber eine Lücke und noch eine lücke.")]]
    hits, total = textindex.find(units, "lucke")
    assert total == 3 and [h["location"] for h in hits] == ["page 1", "page 2", "page 2"]
    assert "»Lücke«" in hits[0]["snippet"] and "»lücke«" in hits[2]["snippet"]
    hits, total = textindex.find(units, "Werkvertragsrecht")
    assert total == 1 and "»Werkvertragsrecht«" in hits[0]["snippet"]
    hits, total = textindex.find(units, "analogie lücke", match="all_words")
    assert total == 1 and hits[0]["location"] == "page 1"
    assert textindex.find(units, "Rechtsfolge")[1] == 0
    with pytest.raises(ValueError):
        textindex.find(units, "   ")


def test_snippet_handles_sharp_s_and_long_text():
    text = "a " * 200 + "die Straße ist gesperrt" + " b" * 200
    hits, _ = textindex.find([["¶1", textindex.clean(text)]], "strasse")
    s = hits[0]["snippet"]
    assert "»Straße«" in s and s.startswith("…") and s.endswith("…") and len(s) < 260


def test_units_for_word_footnotes_and_pdf_labels():
    units = textindex.extract(".docx", make_docx())[0]
    assert ["¶1", "Der Vertrag ist nichtig nach Art. 20 OR."] in units
    pdf = make_pdf(["Vorwort", "Erstes Kapitel über Lücken"], labels=[{"startpage": 1, "prefix": "", "style": "D",
                                                                       "firstpagenum": 150}])
    units, pending = textindex.extract(".pdf", pdf)
    assert pending == [] and units[1][0] == "page 2 (printed 150)" and units[0][0] == "page 1"


def test_find_in_file_and_search_text(live, monkeypatch):
    base, c, fake, audit, _ = live
    fake.files["Literatur/Canaris.pdf"] = make_pdf(
        ["Einleitung", "Die teleologische Reduktion dient der Lücken-\nfeststellung.", "Register"])
    fake.files["Literatur/Scan.pdf"] = make_pdf(["", "Text auf Seite zwei"], scanned=(1,))
    fake.files["Dummy/Alt.doc"] = b"old"
    fake.folders.add("Literatur")
    for k in fake.files:
        fake.etag.setdefault(k, "e1")
    monkeypatch.setattr(textindex, "ocr_page", lambda data, n: "Gescannte teleologische Reduktion")
    token = connect(base)
    names = {t["name"] for t in rpc(base, token, "tools/list")["tools"]}
    assert {"find_in_file", "search_text"} <= names

    res, raw = call(base, token, "find_in_file", path="Literatur/Canaris.pdf", query="Luckenfeststellung")
    assert not raw["isError"] and res["matches"] == 1 and res["hits"][0]["location"] == "page 2"
    res, raw = call(base, token, "find_in_file", path="Dummy/Test.docx", query="nichtig")
    assert res["matches"] == 1 and res["hits"][0]["location"] == "¶1"
    res, raw = call(base, token, "find_in_file", path="Dummy/Alt.doc", query="x")
    assert raw["isError"] and "Old .doc" in res["error"]
    res, raw = call(base, token, "find_in_file", path="Literatur/Scan.pdf", query="teleologische Reduktion")
    assert res["matches"] == 1 and res["hits"][0]["location"] == "page 1" and "not_searched_yet" not in res

    res, raw = call(base, token, "search_text", query="teleologische Reduktion")
    assert not raw["isError"] and [r["path"] for r in res["results"]] == ["Literatur/Canaris.pdf",
                                                                          "Literatur/Scan.pdf"]
    res, _ = call(base, token, "search_text", query="nichtig", path="Dummy")
    assert [r["path"] for r in res["results"]] == ["Dummy/Test.docx"] and res["files_searched"] == 2

    # a changed file is read again; a deleted one is forgotten after a full search
    fake.files["Dummy/Notizen.md"] = "Neu: teleologische Reduktion".encode()
    fake.etag["Dummy/Notizen.md"] = "e2"
    del fake.files["Literatur/Scan.pdf"]
    res, _ = call(base, token, "search_text", query="teleologische Reduktion")
    assert sorted(r["path"] for r in res["results"]) == ["Dummy/Notizen.md", "Literatur/Canaris.pdf"]
    assert c is not None and audit.tail(1)

    log = open(audit.path).read()
    assert "query=" in log and "Lücken" not in log.replace("query='Luckenfeststellung'", "")
    assert '"tool": "indexer"' in log


def test_scanned_pages_are_ocred_in_background(monkeypatch):
    calls = []

    def slow_ocr(data, n):
        calls.append(n)
        return "Seite %d gescannt" % n

    monkeypatch.setattr(textindex, "ocr_page", slow_ocr)
    pdf = make_pdf(["", "", "Text"], scanned=(1, 2))
    idx = textindex.TextIndex()
    ix = textindex.Indexer(idx, lambda p, m: pdf, lambda m: None)
    meta = {"id": "x", "cTag": "c1"}
    entry = ix.process("a.pdf", meta, ocr=False)
    assert entry["pending"] == [1, 2] and entry["units"][0][1] is None
    ix.enqueue("a.pdf", meta)
    import time as _t
    deadline = _t.time() + 10
    while _t.time() < deadline and idx.get("x", "c1")["pending"]:
        _t.sleep(0.05)
    entry = idx.get("x", "c1")
    assert entry["pending"] == [] and entry["units"][1][1] == "Seite 2 gescannt" and calls == [1, 2]


def test_transient_download_error_is_not_remembered():
    idx = textindex.TextIndex()
    state = {"fail": True}

    def download(path, meta):
        if state["fail"]:
            raise GraphError(503, "serviceNotAvailable", "busy")
        return "hallo welt".encode()

    ix = textindex.Indexer(idx, download, lambda m: None)
    with pytest.raises(GraphError):
        ix.process("n.txt", {"id": "n", "eTag": "e"})
    assert idx.get("n", "e") is None
    state["fail"] = False
    assert ix.process("n.txt", {"id": "n", "eTag": "e"})["units"] == [["line 1", "hallo welt"]]

    def too_big(path, meta):
        raise ValueError("File too large (100 MB)")
    ix2 = textindex.Indexer(idx, too_big, lambda m: None)
    assert "too large" in ix2.process("big.pdf", {"id": "b", "eTag": "e"})["error"]


def test_walk_lists_folders_in_parallel(tmp_path):
    import threading
    import time as _t
    from graph import Graph
    tree = {"": ["A", "B", "x.pdf"], "A": ["A1", "a.pdf"], "B": ["b.docx"], "A/A1": ["deep.md"]}
    active, peak, lock = [0], [0], threading.Lock()

    def children(folder):
        with lock:
            active[0] += 1
            peak[0] = max(peak[0], active[0])
        _t.sleep(0.05)
        with lock:
            active[0] -= 1
        return [{"name": n, **({"folder": {"childCount": 1}} if "." not in n else {"file": {}})} for n in tree[folder]]

    g = Graph("id", "secret", "https://x/cb", str(tmp_path / "tok.json"))
    g.children = children
    paths = [p for p, _ in g.walk()]
    assert sorted(paths) == sorted(["A", "B", "x.pdf", "A/A1", "A/a.pdf", "B/b.docx", "A/A1/deep.md"])
    assert peak[0] >= 2  # A and B were listed at the same time


def test_annotate_pdf(live):
    import pymupdf
    base, c, fake, audit, _ = live
    fake.files["Dummy/Urteil.pdf"] = make_pdf(["Erwägung 3.1: Die Haftung entfällt mangels Kausal-\nzusammenhangs.",
                                               "Seite zwei"])
    fake.etag["Dummy/Urteil.pdf"] = "e1"
    token = connect(base)
    res, raw = call(base, token, "annotate_pdf", path="Dummy/Urteil.pdf", annotations=[
        {"page": 1, "quote": "Die Haftung entfällt", "note": "Kernsatz", "color": "green"},
        {"page": 2, "note": "Prüfen"}])
    assert not raw["isError"] and len(res["changes"]) == 2
    doc = pymupdf.open(stream=fake.files["Dummy/Urteil.pdf"], filetype="pdf")
    p1, p2 = doc[0], doc[1]
    a1, = list(p1.annots())
    assert a1.type[1] == "Highlight" and a1.info["content"] == "Kernsatz" and a1.info["title"] == "Anna Muster"
    assert [a.info["content"] for a in p2.annots()] == ["Prüfen"]
    assert "Erwägung 3.1" in p1.get_text("text")  # the text itself is untouched
    before = fake.files["Dummy/Urteil.pdf"]
    res, raw = call(base, token, "annotate_pdf", path="Dummy/Urteil.pdf", annotations=[
        {"page": 1, "quote": "Haftung"}, {"page": 1, "quote": "steht nicht da"}])
    assert raw["isError"] and "not found on page 1" in res["error"] and fake.files["Dummy/Urteil.pdf"] == before
    res, raw = call(base, token, "annotate_pdf", path="Dummy/Urteil.pdf", annotations=[{"page": 9, "note": "x"}])
    assert raw["isError"] and "does not exist" in res["error"]
    res, raw = call(base, token, "annotate_pdf", path="Dummy/Test.docx", annotations=[{"page": 1, "note": "x"}])
    assert raw["isError"]


def test_move_and_delete(live):
    base, c, fake, audit, _ = live
    token = connect(base)
    res, raw = call(base, token, "move_file", path="Dummy/Notizen.md", new_path="Dummy/Notizen alt.md")
    assert not raw["isError"] and "Dummy/Notizen alt.md" in fake.files and "Dummy/Notizen.md" not in fake.files
    fake.files["Dummy/Andere.md"], fake.etag["Dummy/Andere.md"] = b"x", "e1"
    res, raw = call(base, token, "move_file", path="Dummy/Notizen alt.md", new_path="Dummy/Andere.md")
    assert raw["isError"] and "already exists" in res["error"] and fake.files["Dummy/Andere.md"] == b"x"
    res, raw = call(base, token, "move_file", path="Dummy/Notizen alt.md", new_path="Dummy/Notizen.docx")
    assert raw["isError"] and "file type" in res["error"]
    res, raw = call(base, token, "move_file", path="Dummy/Notizen alt.md", new_path="Fehlt/Notizen.md")
    assert raw["isError"] and "Not found" in res["error"]
    fake.folders.add("Archiv")
    res, raw = call(base, token, "move_file", path="Dummy", new_path="Archiv/Dummy")
    assert not raw["isError"] and "Archiv/Dummy/Test.docx" in fake.files
    res, raw = call(base, token, "move_file", path="Archiv", new_path="Archiv/Dummy/Archiv")
    assert raw["isError"] and "into itself" in res["error"]

    # delete: files only, and only with the exact name as confirmation
    res, raw = call(base, token, "delete_file", path="Archiv/Dummy/Test.docx", confirm_name="test.docx")
    assert raw["isError"] and "Archiv/Dummy/Test.docx" in fake.files
    res, raw = call(base, token, "delete_file", path="Archiv/Dummy", confirm_name="Dummy")
    assert raw["isError"] and "folder" in res["error"]
    res, raw = call(base, token, "delete_file", path="Archiv/Dummy/Test.docx", confirm_name="Test.docx")
    assert not raw["isError"] and "recycle bin" in res["note"] and "Archiv/Dummy/Test.docx" not in fake.files
    log = [(e["tool"], e["action"], e["ok"]) for e in audit.tail(50)]
    assert ("delete_file", "delete", True) in log and ("move_file", "move", True) in log


# --------------------------------------------------------------------------- upload_file

import tools as _t  # noqa: E402
import uploads  # noqa: E402


def b64(data: bytes) -> str:
    return base64.b64encode(data).decode()


def split(data: bytes, size: int = 48 * 1024) -> list:
    return [data[i:i + size] for i in range(0, len(data), size)]


def make_tools(tmp_path, fake=None):
    fake = fake or FakeGraph()
    audit = _t.AuditLog(str(tmp_path / "audit.log"), lambda m: None)
    return _t.Tools(fake, audit, "A", "A", uploads_dir=str(tmp_path / "uploads")), fake, audit


def open_uploads(tmp_path) -> list:
    d = tmp_path / "uploads"
    return os.listdir(d) if d.exists() else []


def test_upload_one_call(live):
    base, _, fake, audit, _ = live
    token = connect(base)
    tool = next(t for t in rpc(base, token, "tools/list")["tools"] if t["name"] == "upload_file")
    assert tool["annotations"]["readOnlyHint"] is False and "content" in tool["inputSchema"]["required"]
    data = bytes(range(256)) * 10
    res, raw = call(base, token, "upload_file", path="Dummy/Übung März 2.pdf", content=b64(data))
    assert not raw["isError"]
    assert res == {"saved": "Dummy/Übung März 2.pdf", "size_bytes": 2560, "sha256": hashlib.sha256(data).hexdigest()}
    assert fake.files["Dummy/Übung März 2.pdf"] == data
    last = audit.tail(1)[0]
    assert last["tool"] == "upload_file" and last["action"] == "create" and res["sha256"] in last["detail"]
    res, raw = call(base, token, "upload_file", path="Dummy/Test.docx", content=b64(data))
    assert raw["isError"] and "already exists" in res["error"] and fake.files["Dummy/Test.docx"] != data
    for bad in ("../x.pdf", "Dummy/../../x.pdf", ""):
        assert call(base, token, "upload_file", path=bad, content=b64(data))[1]["isError"]


def test_upload_parts_out_of_order_and_across_restart(tmp_path):
    t, fake, audit = make_tools(tmp_path)
    data = os.urandom(1024 * 1024 + 17)
    parts = split(data)
    n = len(parts)
    first = t.call("upload_file", dict(path="a.pdf", content=b64(parts[0]), part=1, total_parts=n))
    uid = first["upload_id"]
    order = list(range(2, n + 1))
    order[0], order[5] = order[5], order[0]
    for i in order[:-1]:
        res = t.call("upload_file", dict(path="a.pdf", content=b64(parts[i - 1]), part=i, total_parts=n, upload_id=uid))
        assert "a.pdf" not in fake.files and "saved" not in res
    assert audit.tail(50) == []  # parts change nothing in OneDrive
    t, _, audit = make_tools(tmp_path, fake)  # the server slept and started again
    res = t.call("upload_file", dict(path="a.pdf", content=b64(parts[-1]), part=n, total_parts=n, upload_id=uid))
    assert res["size_bytes"] == len(data) and res["sha256"] == hashlib.sha256(data).hexdigest()
    assert fake.files["a.pdf"] == data and open_uploads(tmp_path) == []
    assert len(audit.tail(50)) == 1


def test_upload_missing_part_then_finished(tmp_path):
    t, fake, _ = make_tools(tmp_path)
    uid = t.call("upload_file", dict(path="a.jpg", content=b64(b"one"), part=1, total_parts=3))["upload_id"]
    res = t.call("upload_file", dict(path="a.jpg", content=b64(b"three"), part=3, total_parts=3, upload_id=uid))
    assert "missing: 2" in res["error"] and "a.jpg" not in fake.files
    res = t.call("upload_file", dict(path="a.jpg", content=b64(b"two"), part=2, total_parts=3, upload_id=uid))
    assert fake.files["a.jpg"] == b"onetwothree" and res["saved"] == "a.jpg"


@pytest.mark.parametrize("bad", ["", "abc", "ab$=", "data:application/pdf;base64,AAAA", "äöüß", "AA==AAAA"])
def test_upload_refuses_bad_base64(tmp_path, bad):
    t, fake, _ = make_tools(tmp_path)
    assert "base64" in t.call("upload_file", dict(path="a.pdf", content=bad))["error"]
    assert "a.pdf" not in fake.files


def test_upload_size_limit(tmp_path, monkeypatch):
    t, fake, _ = make_tools(tmp_path)
    monkeypatch.setattr(uploads, "MAX_FILE", 100)
    assert "too large" in t.call("upload_file", dict(path="a", content=b64(b"x" * 101)))["error"]
    uid = t.call("upload_file", dict(path="a", content=b64(b"x" * 60), part=1, total_parts=2))["upload_id"]
    res = t.call("upload_file", dict(path="a", content=b64(b"x" * 60), part=2, total_parts=2, upload_id=uid))
    assert "too large" in res["error"] and "a" not in fake.files and open_uploads(tmp_path) == []
    # sending the same part twice doesn't count twice
    uid = t.call("upload_file", dict(path="a", content=b64(b"x" * 60), part=1, total_parts=2))["upload_id"]
    t.call("upload_file", dict(path="a", content=b64(b"y" * 60), part=1, total_parts=2, upload_id=uid))
    t.call("upload_file", dict(path="a", content=b64(b"z" * 40), part=2, total_parts=2, upload_id=uid))
    assert fake.files["a"] == b"y" * 60 + b"z" * 40


def test_upload_refuses_wrong_part_arguments(tmp_path):
    t, _, _ = make_tools(tmp_path)
    c = b64(b"x")
    assert "both part and total_parts" in t.call("upload_file", dict(path="a", content=c, part=1))["error"]
    assert "not possible" in t.call("upload_file", dict(path="a", content=c, part=3, total_parts=2))["error"]
    assert "upload_id is missing" in t.call("upload_file", dict(path="a", content=c, part=2, total_parts=2))["error"]
    for uid in ("../../etc", "0" * 24):
        assert "Unknown upload_id" in t.call("upload_file", dict(path="a", content=c, part=2, total_parts=2,
                                                                 upload_id=uid))["error"]
    uid = t.call("upload_file", dict(path="a", content=c, part=1, total_parts=2))["upload_id"]
    assert "belongs to" in t.call("upload_file", dict(path="b", content=c, part=2, total_parts=2, upload_id=uid))["error"]


def test_upload_name_taken_meanwhile_and_retry(tmp_path):
    t, fake, _ = make_tools(tmp_path)
    args = dict(path="a", total_parts=2)
    uid = t.call("upload_file", dict(args, content=b64(b"1"), part=1))["upload_id"]
    real = fake.upload

    def busy(*a, **k):
        raise GraphError(503, "serviceNotAvailable", "busy")
    fake.upload = busy
    assert "busy" in t.call("upload_file", dict(args, content=b64(b"2"), part=2, upload_id=uid))["error"]
    fake.upload = real
    fake.files["a"], fake.etag["a"] = b"someone else", "e1"
    assert "already exists" in t.call("upload_file", dict(args, content=b64(b"2"), part=2, upload_id=uid))["error"]
    assert fake.files["a"] == b"someone else" and open_uploads(tmp_path) == []


def test_upload_cleanup_and_open_limit(tmp_path, monkeypatch):
    t, _, _ = make_tools(tmp_path)
    monkeypatch.setattr(uploads, "MAX_OPEN", 1)
    first = dict(path="a", content=b64(b"1"), part=1, total_parts=2)
    uid = t.call("upload_file", first)["upload_id"]
    assert "Too many" in t.call("upload_file", dict(first, path="b"))["error"]
    old = 1_000_000_000
    os.utime(tmp_path / "uploads" / uid, (old, old))
    assert "upload_id" in t.call("upload_file", dict(first, path="b"))
    assert uid not in open_uploads(tmp_path)


def test_upload_parallel_parts_save_once(tmp_path):
    from concurrent.futures import ThreadPoolExecutor
    t, fake, _ = make_tools(tmp_path)
    data = os.urandom(300_000)
    parts = split(data, 10_000)
    n = len(parts)
    uid = t.call("upload_file", dict(path="a", content=b64(parts[0]), part=1, total_parts=n))["upload_id"]
    with ThreadPoolExecutor(8) as pool:
        res = list(pool.map(lambda i: t.call("upload_file", dict(path="a", content=b64(parts[i - 1]), part=i,
                                                                 total_parts=n, upload_id=uid)), range(2, n + 1)))
    assert sum("saved" in r for r in res) == 1 and fake.files["a"] == data


def test_live_check_script(live, tmp_path, monkeypatch, capsys):
    """The script for the real server, run here against the fake OneDrive with a pretend synced folder."""
    import live_check
    base, _, fake, _, _ = live
    real = fake.upload

    def synced(path, data, **k):
        res = real(path, data, **k)
        target = tmp_path / "sync" / path
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)
        return res
    fake.upload = synced
    args = (base, str(tmp_path / "sync"), "correct-horse-battery-staple", str(tmp_path / "data" / "client"))
    assert live_check.run(*args), capsys.readouterr().out
    assert live_check.run_link(*args, sync_seconds=5), capsys.readouterr().out
    monkeypatch.setattr(live_check, "SYNC_SECONDS", 0)
    fake.upload = real  # nothing arrives on the Mac: the check must fail
    monkeypatch.setattr(live_check.time, "strftime", lambda *a: "second-run")
    assert not live_check.run(*args)
    assert not live_check.run_link(*args, sync_seconds=0)


# --------------------------------------------------------------------------- create_upload_link

import subprocess  # noqa: E402

import links  # noqa: E402


def curl(url, file, *extra):
    r = subprocess.run(["curl", "-sS", "-m", "20", "-w", "\\n%{http_code}", *extra, "-T", str(file), url],
                       capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    body, _, status = r.stdout.rpartition("\n")
    return int(status), json.loads(body)


def make_link(base, token, path, data, **over):
    args = {"path": path, "size_bytes": len(data), "sha256": hashlib.sha256(data).hexdigest(), **over}
    return call(base, token, "create_upload_link", **args)


@pytest.fixture()
def pdf(tmp_path):
    data = make_pdf(["Rechnung"]) + b"\n%" + os.urandom(1_500_000)  # over 1 MB: curl asks first (Expect: 100-continue)
    f = tmp_path / "Rechnung März.pdf"
    f.write_bytes(data)
    return f, data


def test_link_upload_with_curl(live, pdf):
    base, c, fake, audit, tmp = live
    logged = []
    c.log = logged.append
    token = connect(base)
    f, data = pdf
    res, raw = make_link(base, token, "Dummy/Rechnung März.pdf", data)
    assert not raw["isError"] and res["upload_url"].startswith(base + "/upload/") and "saved" not in res
    assert "Dummy/Rechnung März.pdf" not in fake.files
    url = res["upload_url"]
    secret = url.rsplit("/", 1)[1]
    assert secret not in "".join(os.listdir(tmp / "links"))
    assert http("GET", url)[0] == 404 and http("POST", url, {})[0] == 404  # upload only, and still usable
    status, out = curl(url, f)
    assert status == 201 and out == {"saved": "Dummy/Rechnung März.pdf", "size_bytes": len(data),
                                     "sha256": hashlib.sha256(data).hexdigest()}
    assert fake.files["Dummy/Rechnung März.pdf"] == data
    status, out = curl(url, f)  # once only
    assert status == 404 and "already used" in out["error"]
    assert os.listdir(tmp / "links") == []
    entries = audit.tail(5)
    assert [e["tool"] for e in entries] == ["create_upload_link", "upload_link"] and all(e["ok"] for e in entries)
    assert secret not in open(audit.path).read() and secret not in "".join(logged)
    assert any("/upload/(hidden)" in m for m in logged)


def test_link_refuses_other_files_and_is_used_up(live, pdf, tmp_path):
    base, _, fake, audit, _ = live
    token = connect(base)
    f, data = pdf
    other = tmp_path / "other.pdf"
    for content, word in ((data[:-1] + b"X", "SHA-256"), (data + b"X", "size"), (data[:100], "size")):
        if content == data:
            content = data[:-1] + b"Y"
        other.write_bytes(content)
        url = make_link(base, token, "Dummy/a.pdf", data)[0]["upload_url"]
        status, out = curl(url, other)
        assert status == 400 and word in out["error"], out
        assert curl(url, f)[0] == 404
        assert audit.tail(1)[0]["ok"] is False
    url = make_link(base, token, "Dummy/a.pdf", data)[0]["upload_url"]
    assert curl(url, f, "-H", "Transfer-Encoding: chunked")[0] == 411
    assert "Dummy/a.pdf" not in fake.files
    assert curl(base + "/upload/" + "A" * 43, f)[0] == 404
    assert curl(base + "/upload/../mcp", f, "--path-as-is")[0] == 404
    assert curl(base + "/mcp", f)[0] == 404


def test_link_arguments_are_checked_first(live):
    base, _, _, _, tmp = live
    token = connect(base)
    for over, word in (({"path": "../a.pdf"}, "Invalid path"), ({"path": "Dummy/Test.docx"}, "already exists"),
                       ({"path": ""}, "file name"), ({"size_bytes": 10 * 1024 * 1024 + 1}, "too large"),
                       ({"size_bytes": 0}, "size_bytes"), ({"sha256": "abc"}, "sha256")):
        res, raw = make_link(base, token, **{"path": "Dummy/a.pdf", "data": b"x", **over})
        assert raw["isError"] and word in res["error"], res
    assert not (tmp / "links").exists()
    tool = next(t for t in rpc(base, token, "tools/list")["tools"] if t["name"] == "create_upload_link")
    assert tool["annotations"]["readOnlyHint"] is False
    assert "create_upload_link FIRST" in rpc(base, token, "initialize")["instructions"]


def test_link_never_overwrites_and_expires(live, pdf, monkeypatch):
    base, _, fake, _, _ = live
    token = connect(base)
    f, data = pdf
    url = make_link(base, token, "Dummy/a.pdf", data)[0]["upload_url"]
    fake.files["Dummy/a.pdf"], fake.etag["Dummy/a.pdf"] = b"someone else", "e1"
    status, out = curl(url, f)
    assert status == 409 and "already exists" in out["error"] and fake.files["Dummy/a.pdf"] == b"someone else"
    url = make_link(base, token, "Dummy/b.pdf", data)[0]["upload_url"]
    now = links.time.time()
    monkeypatch.setattr(links.time, "time", lambda: now + 601)
    status, out = curl(url, f)
    assert status == 404 and "Dummy/b.pdf" not in fake.files


def test_link_survives_restart_and_works_once_in_parallel(tmp_path):
    from concurrent.futures import ThreadPoolExecutor
    token = links.LinkStore(str(tmp_path / "l")).create("a.pdf", 1, "0" * 64)
    store = links.LinkStore(str(tmp_path / "l"))
    with ThreadPoolExecutor(8) as pool:
        got = list(pool.map(lambda _: store.take(token), range(16)))
    assert [g["path"] for g in got if g] == ["a.pdf"]


def test_link_open_limit_and_cleanup(tmp_path, monkeypatch):
    monkeypatch.setattr(links, "MAX_OPEN", 1)
    store = links.LinkStore(str(tmp_path / "l"))
    store.create("a", 1, "0" * 64)
    with pytest.raises(ValueError, match="Too many"):
        store.create("b", 1, "0" * 64)
    f = tmp_path / "l" / os.listdir(tmp_path / "l")[0]
    os.utime(f, (1, 1))
    store.create("b", 1, "0" * 64)
    assert len(os.listdir(tmp_path / "l")) == 1


def test_link_onedrive_trouble_and_cut_off(tmp_path):
    t, fake, _ = make_tools(tmp_path)

    def link():
        r = t.t_create_upload_link("a.pdf", 3, hashlib.sha256(b"abc").hexdigest())
        return r["upload_url"].rsplit("/", 1)[1]
    status, out = t.receive_upload(link(), 3, lambda n: b"ab")
    assert status == 400 and "cut off" in out["error"]

    def fail(e):
        def upload(*a, **k):
            raise e
        return upload
    fake.upload = fail(GraphError(503, "x", "busy"))
    status, out = t.receive_upload(link(), 3, lambda n: b"abc")
    assert status == 502 and "busy" in out["error"]
    fake.upload = fail(urllib.error.URLError("reset"))
    status, out = t.receive_upload(link(), 3, lambda n: b"abc")
    assert status == 502 and "not certain" in out["error"]
