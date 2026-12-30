"""One-time links (create_upload_link, create_download_link): what each may do, kept on the encrypted volume.

A link is good for one attempt, 10 minutes, and exactly one path; an upload also for one size and SHA-256. Only a hash of its token
is stored, and it is on disk because the server may sleep between creating the link and the upload.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import secrets
import threading
import time
from typing import Dict, Optional

LINK_SECONDS = 10 * 60
MAX_OPEN = 50

_TOKEN = re.compile(r"[A-Za-z0-9_-]{43}")
_FILE = re.compile(r"[0-9a-f]{64}\.json")


class LinkStore:
    def __init__(self, root: str):
        self.root = root
        self.lock = threading.Lock()

    def _file(self, token: str) -> str:
        return os.path.join(self.root, hashlib.sha256(token.encode()).hexdigest() + ".json")

    def _cleanup(self) -> int:
        """Remove expired links; returns how many are still open."""
        left = 0
        for n in os.listdir(self.root):
            if not _FILE.fullmatch(n):
                continue
            p = os.path.join(self.root, n)
            if os.path.getmtime(p) < time.time() - LINK_SECONDS:
                os.remove(p)
            else:
                left += 1
        return left

    def create(self, path: str, size: int = 0, sha256: str = "", kind: str = "upload", replace: str = "") -> str:
        """replace: the version of the existing file that an upload may overwrite ('' = only a new file)."""
        with self.lock:
            os.makedirs(self.root, mode=0o700, exist_ok=True)
            if self._cleanup() >= MAX_OPEN:
                raise ValueError("Too many open links (%d). They expire after 10 minutes; try again then." % MAX_OPEN)
            token = secrets.token_urlsafe(32)
            fd = os.open(self._file(token), os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump({"path": path, "size": size, "sha256": sha256, "kind": kind, "replace": replace, "expires": time.time() + LINK_SECONDS}, f)
            return token

    def take(self, token: str, kind: str = "upload") -> Optional[Dict]:
        """What the link allows, and the link is used up; None if it is unknown, used or expired."""
        if not _TOKEN.fullmatch(token):
            return None
        with self.lock:
            p = self._file(token)
            try:
                with open(p, encoding="utf-8") as f:
                    link = json.load(f)
            except FileNotFoundError:
                return None
            if link.get("kind", "upload") != kind:
                return None
            os.remove(p)
        return link if link["expires"] > time.time() else None
