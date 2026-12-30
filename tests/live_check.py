"""Check upload_file and create_upload_link against the real server. Run by the owner on a Mac with the OneDrive app:

    uv run --python 3.13 --with-requirements requirements.txt python tests/live_check.py
    (add --link to check only create_upload_link, with one PDF sent by curl)

It signs in like Claude does (passphrase from the Mac's Keychain, or typed), uploads test files into
_Connector-Test, waits until OneDrive has synced them to this Mac, and compares the SHA-256 hashes there.
Nothing else is touched, and the sign-in is revoked at the end. Delete _Connector-Test afterwards.
"""

from __future__ import annotations

import base64
import getpass
import hashlib
import io
import json
import os
import random
import re
import secrets
import subprocess
import sys
import tempfile
import time
import unicodedata
import urllib.error
import urllib.request
from urllib.parse import parse_qs, urlencode, urlparse

HERE = os.path.dirname(os.path.abspath(__file__))
REDIRECT = "https://claude.ai/api/mcp/auth_callback"  # the only client the server accepts; never opened here
FOLDER = "_Connector-Test"
PART = 48 * 1024  # 64 KB of base64, as Claude sends it
SYNC_SECONDS = 180


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *a, **k):
        return None


def http(method, url, data=None, token="", form=False):
    body, h = None, {}
    if data is not None:
        body = urlencode(data).encode() if form else json.dumps(data).encode()
        h["Content-Type"] = "application/x-www-form-urlencoded" if form else "application/json"
    if token:
        h["Authorization"] = "Bearer " + token
    try:
        r = urllib.request.build_opener(NoRedirect).open(
            urllib.request.Request(url, data=body, method=method, headers=h), timeout=120)
        return r.status, r.headers, r.read()
    except urllib.error.HTTPError as e:
        return e.code, e.headers, e.read()


def passphrase() -> str:
    try:
        r = subprocess.run(["security", "find-generic-password", "-s", "onedrive-mcp", "-w"],
                           capture_output=True, text=True)
        if r.returncode == 0 and r.stdout.strip():
            return r.stdout.strip()
    except FileNotFoundError:
        pass
    return getpass.getpass("Connector passphrase: ").strip()


def sign_in(base: str, phrase: str, cache: str) -> tuple:
    verifier = secrets.token_urlsafe(48)
    challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()

    def authorize(cid):
        return http("GET", base + "/authorize?" + urlencode({
            "client_id": cid, "response_type": "code", "code_challenge": challenge,
            "code_challenge_method": "S256", "state": "s", "redirect_uri": REDIRECT}))

    # Reuse one registration: the server keeps 20 and drops the oldest, which could be Claude's own.
    cid = open(cache).read().strip() if os.path.exists(cache) else ""
    st, _, page = authorize(cid) if cid else (400, None, b"")
    if st != 200:
        st, _, b = http("POST", base + "/register", {"redirect_uris": [REDIRECT], "client_name": "live_check",
                                                     "token_endpoint_auth_method": "none"})
        if st != 201:
            sys.exit("Could not register with the server (%d)." % st)
        cid = json.loads(b)["client_id"]
        os.makedirs(os.path.dirname(cache), exist_ok=True)
        with open(cache, "w") as f:
            f.write(cid)
        st, _, page = authorize(cid)
    req = page.decode().split('name="req" value="')[1].split('"')[0]
    st, h, _ = http("POST", base + "/login", {"req": req, "passphrase": phrase}, form=True)
    if st != 302:
        sys.exit("Sign-in refused (%d): wrong passphrase, or locked for 15 minutes." % st)
    code = parse_qs(urlparse(h["Location"]).query)["code"][0]
    st, _, b = http("POST", base + "/token", {"grant_type": "authorization_code", "code": code, "client_id": cid,
                                              "code_verifier": verifier}, form=True)
    if st != 200:
        sys.exit("Sign-in failed (%d)." % st)
    return json.loads(b)["access_token"], cid


def make_pdf(text: str, noise: int = 0) -> bytes:
    import pymupdf
    doc = pymupdf.open()
    doc.new_page().insert_text((72, 72), text)
    if noise:
        doc.embfile_add("noise.bin", random.randbytes(noise))
    return doc.tobytes()


def make_jpg() -> bytes:
    from PIL import Image
    buf = io.BytesIO()
    Image.effect_noise((120, 120), 60).convert("RGB").save(buf, "JPEG")
    return buf.getvalue()


def find_local(folder: str, name: str):
    """The Mac may store umlauts decomposed, so compare normalized names."""
    want = unicodedata.normalize("NFC", name)
    if os.path.isdir(folder):
        for n in os.listdir(folder):
            if unicodedata.normalize("NFC", n) == want:
                return os.path.join(folder, n)
    return None


def run(base: str, local_root: str, phrase: str, cache: str) -> bool:
    token, cid = sign_in(base, phrase, cache)
    ok = True

    def check(label, good, detail=""):
        nonlocal ok
        ok = ok and good
        print("%s  %s%s" % ("OK    " if good else "FAILED", label, "  (%s)" % detail if detail else ""), flush=True)

    def call(**args):
        st, _, b = http("POST", base + "/mcp", {"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {
            "name": "upload_file", "arguments": args}}, token)
        if st != 200:
            return {"error": "HTTP %d" % st}
        reply = json.loads(b)
        if "error" in reply:
            return {"error": reply["error"]["message"]}
        return json.loads(reply["result"]["content"][0]["text"])

    def upload(path, data):
        if len(data) <= PART:
            return call(path=path, content=base64.b64encode(data).decode()), 1
        chunks = [data[i:i + PART] for i in range(0, len(data), PART)]
        extra, res = {}, {}
        for n, c in enumerate(chunks, 1):
            res = call(path=path, content=base64.b64encode(c).decode(), part=n, total_parts=len(chunks), **extra)
            if "error" in res:
                break
            extra = {"upload_id": res.get("upload_id")}
        return res, len(chunks)

    try:
        run_id = time.strftime("%Y%m%d-%H%M%S")
        files = [("small PDF", "%s klein.pdf" % run_id, make_pdf("Small test file")),
                 ("PDF of about 1 MB", "%s gross.pdf" % run_id, make_pdf("Large test file", 1024 * 1024)),
                 ("JPG", "%s bild.jpg" % run_id, make_jpg()),
                 ("umlauts and spaces", "%s Übung für Köln, Größe ä ö ü.pdf" % run_id, make_pdf("Umlaut test file"))]
        saved = []
        for label, name, data in files:
            res, n = upload(FOLDER + "/" + name, data)
            good = res.get("sha256") == hashlib.sha256(data).hexdigest() and res.get("size_bytes") == len(data) \
                and "warning" not in res
            check("upload: " + label, good, res.get("error") or res.get("warning")
                  or "%d bytes in %d part%s" % (len(data), n, "" if n == 1 else "s"))
            if good:
                saved.append((label, name, data))
        res, _ = upload(FOLDER + "/" + files[0][1], make_pdf("This must not replace the first file"))
        check("existing file is refused", "already exists" in res.get("error", ""), res.get("error", "it was accepted!"))
        res = call(path=FOLDER + "/../escape.pdf", content="AAAA")
        check("path with '..' is refused", "error" in res)
        res = call(path=FOLDER + "/kaputt.pdf", content="not base64!")
        check("invalid base64 is refused", "base64" in res.get("error", ""))

        folder = os.path.join(local_root, FOLDER)
        print("Waiting for OneDrive to sync the files to this Mac (up to %d minutes) ..." % (SYNC_SECONDS // 60), flush=True)
        deadline = time.time() + SYNC_SECONDS
        for label, name, data in saved:
            path, digest = None, ""
            while True:
                path = find_local(folder, name)
                if path:
                    try:
                        with open(path, "rb") as f:
                            digest = hashlib.sha256(f.read()).hexdigest()
                    except OSError:
                        digest = ""
                if digest == hashlib.sha256(data).hexdigest() or time.time() > deadline:
                    break
                time.sleep(2)
            check("same file in OneDrive: " + label, digest == hashlib.sha256(data).hexdigest(),
                  "SHA-256 " + digest[:12] + "..." if digest else "not synced to %s" % folder)
    finally:
        http("POST", base + "/revoke", {"token": token, "client_id": cid}, form=True)
    print("\n%s You can delete the folder %s in OneDrive." % (
        "All checks passed." if ok else "Some checks FAILED; copy this output for Claude.", FOLDER))
    return ok


def run_link(base: str, local_root: str, phrase: str, cache: str, sync_seconds: int = 60) -> bool:
    """One PDF through a one-time link, sent with curl."""
    token, cid = sign_in(base, phrase, cache)
    results = []

    def check(label, good, detail=""):
        results.append(bool(good))
        print("%s  %s%s" % ("OK    " if good else "FAILED", label, "  (%s)" % detail if detail else ""), flush=True)

    def curl(url, file):
        r = subprocess.run(["curl", "-sS", "-m", "60", "-T", file, url], capture_output=True, text=True)
        try:
            return json.loads(r.stdout)
        except ValueError:
            return {"error": (r.stderr or r.stdout)[:200].replace(url, "(link)")}

    try:
        data = make_pdf("Test PDF for create_upload_link", 1024 * 1024)
        digest = hashlib.sha256(data).hexdigest()
        name = time.strftime("%Y%m%d-%H%M%S") + " Link Prüfung.pdf"
        st, _, b = http("POST", base + "/mcp", {"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {
            "name": "create_upload_link", "arguments": {"path": FOLDER + "/" + name, "size_bytes": len(data),
                                                        "sha256": digest}}}, token)
        res = json.loads(json.loads(b)["result"]["content"][0]["text"]) if st == 200 else {"error": "HTTP %d" % st}
        url = res.get("upload_url", "")
        check("link created", url.startswith(base + "/upload/"), res.get("error", ""))
        if url:
            with tempfile.TemporaryDirectory() as d:
                file = os.path.join(d, "test.pdf")
                with open(file, "wb") as f:
                    f.write(data)
                res = curl(url, file)
                good = res.get("saved") == FOLDER + "/" + name and res.get("sha256") == digest \
                    and res.get("size_bytes") == len(data) and "warning" not in res
                check("PDF sent with curl and saved", good, res.get("error") or res.get("warning") or "%d bytes" % len(data))
                res = curl(url, file)
                check("the same link does not work twice", "already used" in res.get("error", ""), res.get("error", ""))
            print("Waiting for OneDrive to sync the file to this Mac (up to %d seconds) ..." % sync_seconds, flush=True)
            deadline, got = time.time() + sync_seconds, ""
            while good:
                path = find_local(os.path.join(local_root, FOLDER), name)
                try:
                    with open(path or "", "rb") as f:
                        got = hashlib.sha256(f.read()).hexdigest()
                except OSError:
                    got = ""
                if got == digest or time.time() > deadline:
                    break
                time.sleep(1)
            check("same file in OneDrive", got == digest, "SHA-256 " + got[:12] + "..." if got else "not synced in time")
    finally:
        http("POST", base + "/revoke", {"token": token, "client_id": cid}, form=True)
    print("\n%s" % ("All checks passed. You can delete the folder %s in OneDrive." % FOLDER if all(results)
                    else "Some checks FAILED; copy this output for Claude."))
    return all(results)


def main() -> None:
    with open(os.path.join(HERE, "..", "fly.toml"), encoding="utf-8") as f:
        cfg = f.read()

    def setting(key):
        return re.search(r"^\s*%s\s*=\s*['\"](.+?)['\"]" % key, cfg, re.M).group(1)

    root = os.path.join(os.path.expanduser("~/OneDrive"), setting("APP_FOLDER"))
    if not os.path.isdir(root):
        sys.exit("The synced OneDrive folder was not found: %s" % root)
    cache = os.path.join(HERE, "..", "data", "live_check_client")
    check = run_link if "--link" in sys.argv[1:] else run
    sys.exit(0 if check("https://" + setting("PUBLIC_HOST"), root, passphrase(), cache) else 1)


if __name__ == "__main__":
    main()
