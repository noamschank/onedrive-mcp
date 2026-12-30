"""Microsoft Graph client, limited to the app's own OneDrive folder (Files.ReadWrite.AppFolder).

Every path the tools accept is relative to that folder (Graph's "special/approot"); this module never
builds a URL to any other place in the drive, and Microsoft refuses such requests for this scope anyway.

The Microsoft refresh token lives in a JSON file (mode 0600) on the encrypted Fly.io volume, never in
code or environment variables. Standard library only.
"""

from __future__ import annotations

import base64
import hashlib
import json
import os
import secrets
import threading
import time
import urllib.error
import urllib.request
from typing import Any, Dict, Iterator, List, Optional, Tuple
from urllib.parse import quote, urlencode

AUTH = "https://login.microsoftonline.com/consumers/oauth2/v2.0"
GRAPH = "https://graph.microsoft.com/v1.0"
SCOPES = "Files.ReadWrite.AppFolder offline_access"
APPROOT = "/me/drive/special/approot"
SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024
CHUNK = 320 * 1024 * 10  # upload sessions need multiples of 320 KiB
MAX_DOWNLOAD = 60 * 1024 * 1024


class GraphError(Exception):
    def __init__(self, status: int, code: str, message: str):
        super().__init__(message)
        self.status, self.code, self.message = status, code, message


class NotConnected(Exception):
    pass


# OneDrive names can't contain "?". The OneDrive app on a Mac stores such a name like this and shows "?" there.
QUESTION = "&#x3f;"


def show_name(name: str) -> str:
    return name.replace(QUESTION, "?")


def clean_path(path: Optional[str]) -> str:
    """'Folder/Sub/file.docx' relative to the app folder; refuses anything that could climb out."""
    p = (path or "").replace("\\", "/").strip().strip("/")
    if p in ("", "."):
        return ""
    p = p.replace("?", QUESTION)
    parts = p.split("/")
    for part in parts:
        if part in ("", ".", "..") or part.strip() != part or any(ch in part for ch in '"*:<>?|') \
                or any(ord(ch) < 32 for ch in part):
            raise ValueError("Invalid path: %r (use names like 'Folder/file.docx', relative to the app folder)" % path)
    return "/".join(parts)


def item_url(path: str) -> str:
    p = clean_path(path)
    if not p:
        return APPROOT
    return APPROOT + ":/" + "/".join(quote(s, safe="") for s in p.split("/")) + ":"


class Graph:
    def __init__(self, client_id: str, client_secret: str, redirect_uri: str, token_path: str):
        self.client_id, self.client_secret, self.redirect_uri = client_id, client_secret, redirect_uri
        self.token_path = token_path
        self.lock = threading.Lock()
        self.tok: Optional[Dict[str, Any]] = None
        if os.path.exists(token_path):
            with open(token_path, encoding="utf-8") as f:
                self.tok = json.load(f)

    # ---- sign-in (once, by the owner, via /ms/login)
    def auth_url(self) -> Tuple[str, str, str]:
        state, verifier = secrets.token_urlsafe(24), secrets.token_urlsafe(48)
        challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
        url = AUTH + "/authorize?" + urlencode({
            "client_id": self.client_id, "response_type": "code", "redirect_uri": self.redirect_uri,
            "response_mode": "query", "scope": SCOPES, "state": state, "prompt": "select_account",
            "code_challenge": challenge, "code_challenge_method": "S256"})
        return url, state, verifier

    def redeem(self, code: str, verifier: str) -> None:
        self._token_request({"grant_type": "authorization_code", "code": code, "redirect_uri": self.redirect_uri,
                             "code_verifier": verifier})

    def connected(self) -> bool:
        return bool(self.tok and self.tok.get("refresh_token"))

    def _save(self) -> None:
        tmp = self.token_path + ".tmp"
        fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(self.tok, f)
        os.replace(tmp, self.token_path)

    def _token_request(self, fields: Dict[str, str]) -> None:
        body = urlencode({"client_id": self.client_id, "client_secret": self.client_secret,
                          "scope": SCOPES, **fields}).encode()
        req = urllib.request.Request(AUTH + "/token", data=body, method="POST",
                                     headers={"Content-Type": "application/x-www-form-urlencoded"})
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                data = json.load(r)
        except urllib.error.HTTPError as e:
            try:
                err = json.load(e)
            except Exception:
                err = {}
            if err.get("error") == "invalid_grant":
                self.tok = None
                if os.path.exists(self.token_path):
                    os.remove(self.token_path)
                raise NotConnected("The Microsoft sign-in has expired. Open /ms/login on the connector to sign in again.")
            raise GraphError(e.code, err.get("error", "token_error"), err.get("error_description", "")[:300])
        granted = {s.rsplit("/", 1)[-1] for s in (data.get("scope") or "").split()}
        if any(s.lower() in ("files.readwrite", "files.readwrite.all", "files.read", "files.read.all")
               for s in granted):
            # Defence in depth: if the app registration ever gains wider rights, refuse to use them.
            raise GraphError(403, "scope_too_wide", "Microsoft granted more than the app folder (%s). "
                                                     "Remove the extra permission in Azure." % " ".join(sorted(granted)))
        self.tok = {"access_token": data["access_token"],
                    "refresh_token": data.get("refresh_token") or (self.tok or {}).get("refresh_token"),
                    "expires_at": time.time() + int(data.get("expires_in", 3600)) - 120}
        self._save()

    def _access(self) -> str:
        with self.lock:
            if not self.connected():
                raise NotConnected("OneDrive is not connected yet. Open /ms/login on the connector and sign in "
                                   "with the private Microsoft account.")
            if self.tok.get("expires_at", 0) < time.time():
                self._token_request({"grant_type": "refresh_token", "refresh_token": self.tok["refresh_token"]})
            return self.tok["access_token"]

    # ---- HTTP
    def request(self, method: str, path: str, body: Any = None, headers: Optional[Dict[str, str]] = None,
                raw: bool = False) -> Any:
        url = path if path.startswith("https://graph.microsoft.com/") else GRAPH + path
        h = {"Authorization": "Bearer " + self._access(), **(headers or {})}
        data = None
        if body is not None:
            if isinstance(body, (bytes, bytearray)):
                data = bytes(body)
                h.setdefault("Content-Type", "application/octet-stream")
            else:
                data = json.dumps(body).encode()
                h["Content-Type"] = "application/json"
        req = urllib.request.Request(url, data=data, method=method, headers=h)
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                payload = r.read()
        except urllib.error.HTTPError as e:
            try:
                err = json.load(e).get("error", {})
            except Exception:
                err = {}
            raise GraphError(e.code, err.get("code", "error"), err.get("message", str(e))[:300])
        if raw:
            return payload
        return json.loads(payload) if payload else {}

    # ---- app folder
    def approot(self) -> dict:
        return self.request("GET", APPROOT + "?$select=id,name,webUrl,parentReference")

    def item(self, path: str) -> dict:
        return self.request("GET", item_url(path))

    def children(self, path: str, limit: int = 500) -> List[dict]:
        url = item_url(path) + "/children?$top=200&$select=id,name,size,lastModifiedDateTime,folder,file,eTag,cTag"
        out: List[dict] = []
        while url and len(out) < limit:
            page = self.request("GET", url)
            out.extend(page.get("value", []))
            url = page.get("@odata.nextLink")
        return out[:limit]

    def walk(self, path: str = "", max_items: int = 5000) -> Iterator[Tuple[str, dict]]:
        """(relative path, item) for everything below path, breadth-first. The folders of one level are
        listed in parallel, since each listing is a round trip to Microsoft."""
        from concurrent.futures import ThreadPoolExecutor
        level, seen = [clean_path(path)], 0
        with ThreadPoolExecutor(max_workers=8) as pool:
            while level:
                listings = pool.map(lambda f: (f, self.children(f)), level)
                level = []
                for folder, items in listings:
                    for it in items:
                        rel = (folder + "/" if folder else "") + it["name"]
                        seen += 1
                        if seen > max_items:
                            return
                        yield rel, it
                        if "folder" in it and it["folder"].get("childCount", 1):
                            level.append(rel)

    def download(self, path: str, meta: Optional[dict] = None) -> Tuple[bytes, dict]:
        meta = meta or self.item(path)
        if "folder" in meta:
            raise ValueError("%s is a folder" % path)
        if meta.get("size", 0) > MAX_DOWNLOAD:
            raise ValueError("File too large (%d MB)" % (meta["size"] // 1048576))
        url = meta.get("@microsoft.graph.downloadUrl")
        if not url:
            return self.request("GET", item_url(path) + "/content", raw=True), meta
        # Pre-authenticated short-lived URL: fetched without our token.
        with urllib.request.urlopen(urllib.request.Request(url), timeout=120) as r:
            return r.read(MAX_DOWNLOAD + 1), meta

    def _fetch(self, url: str) -> bytes:
        """GET an address that may redirect to a pre-authenticated one; that one never gets our token."""
        class Stay(urllib.request.HTTPRedirectHandler):
            def redirect_request(self, *a: Any, **k: Any) -> None:
                return None
        req = urllib.request.Request(GRAPH + url, headers={"Authorization": "Bearer " + self._access()})
        try:
            with urllib.request.build_opener(Stay).open(req, timeout=60) as r:
                return r.read(MAX_DOWNLOAD + 1)
        except urllib.error.HTTPError as e:
            if e.code in (301, 302, 303, 307, 308) and (e.headers.get("Location") or "").startswith("https://"):
                try:
                    with urllib.request.urlopen(urllib.request.Request(e.headers["Location"]), timeout=120) as r:
                        return r.read(MAX_DOWNLOAD + 1)
                except urllib.error.HTTPError as e2:
                    raise GraphError(e2.code, "download_failed", "The file could not be fetched.")
            try:
                err = json.load(e).get("error", {})
            except Exception:
                err = {}
            raise GraphError(e.code, err.get("code", "error"), err.get("message", str(e))[:300])

    def pdf(self, meta: dict) -> bytes:
        """The Office file as PDF, converted by Microsoft."""
        return self._fetch(self._items_url(meta["id"]) + "/content?format=pdf")

    def versions(self, meta: dict) -> List[dict]:
        """Newest first; the first one is the current content."""
        return self.request("GET", self._items_url(meta["id"]) + "/versions").get("value", [])

    def version_content(self, meta: dict, version_id: str) -> bytes:
        return self._fetch(self._items_url(meta["id"]) + "/versions/" + quote(version_id, safe="") + "/content")

    def upload(self, path: str, data: bytes, *, if_match: Optional[str] = None, new: bool = False) -> dict:
        """Replace a file (if_match = its eTag when read, so a change made meanwhile is not overwritten)
        or create one (new=True: fails if the name is taken)."""
        p = clean_path(path)
        if not p:
            raise ValueError("Missing file name")
        headers = {"If-Match": if_match} if if_match else {}
        conflict = "fail" if new else "replace"
        if len(data) <= SIMPLE_UPLOAD_MAX:
            return self.request("PUT", item_url(p) + "/content?@microsoft.graph.conflictBehavior=" + conflict,
                                body=data, headers=headers)
        session = self.request("POST", item_url(p) + "/createUploadSession",
                               body={"item": {"@microsoft.graph.conflictBehavior": conflict}}, headers=headers)
        up, total, result = session["uploadUrl"], len(data), {}
        for start in range(0, total, CHUNK):
            chunk = data[start:start + CHUNK]
            req = urllib.request.Request(up, data=chunk, method="PUT", headers={
                "Content-Length": str(len(chunk)),
                "Content-Range": "bytes %d-%d/%d" % (start, start + len(chunk) - 1, total)})
            try:
                with urllib.request.urlopen(req, timeout=120) as r:
                    payload = r.read()
            except urllib.error.HTTPError as e:
                raise GraphError(e.code, "upload_failed", "Upload failed at byte %d" % start)
            result = json.loads(payload) if payload else {}
        return result

    def _items_url(self, item_id: str) -> str:
        return "/me/drive/items/" + quote(item_id, safe="")

    def move(self, meta: dict, new_path: str) -> dict:
        """Rename and/or move an item (meta from item()) to new_path inside the app folder. Fails if the
        name is taken (never overwrites) or if the item changed since it was looked up (If-Match)."""
        p = clean_path(new_path)
        if not p:
            raise ValueError("Missing new name")
        parent, _, name = p.rpartition("/")
        parent_id = (self.item(parent) if parent else self.approot())["id"]
        headers = {"If-Match": meta["eTag"]} if meta.get("eTag") else {}
        return self.request("PATCH", self._items_url(meta["id"]) + "?@microsoft.graph.conflictBehavior=fail",
                            body={"name": name, "parentReference": {"id": parent_id}}, headers=headers)

    def delete(self, meta: dict) -> None:
        """Delete an item (meta from item()). In a personal OneDrive it goes to the recycle bin."""
        headers = {"If-Match": meta["eTag"]} if meta.get("eTag") else {}
        self.request("DELETE", self._items_url(meta["id"]), headers=headers)

    def create_folder(self, path: str) -> dict:
        p = clean_path(path)
        if not p:
            raise ValueError("Missing folder name")
        parent, _, name = p.rpartition("/")
        # Graph refuses POST on path-style addresses, so address the parent folder by its id.
        parent_id = (self.item(parent) if parent else self.approot())["id"]
        target = "/me/drive/items/" + quote(parent_id, safe="")
        return self.request("POST", target + "/children", body={
            "name": name, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"})
