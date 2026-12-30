"""Files sent in several parts (upload_file): parts wait on the encrypted volume until all have arrived.

Claude can pass about 64 KB per call, and the server may sleep between two calls, so nothing is kept in
memory. Each unfinished upload is a folder (mode 0700) with a small JSON file and one file per part. It is
removed as soon as the file is saved, and after 24 hours if it was never finished.
"""

from __future__ import annotations

import base64
import binascii
import json
import os
import re
import secrets
import shutil
import threading
import time
from typing import Any, Dict, List, Optional

MAX_FILE = 10 * 1024 * 1024
MAX_PARTS = 2000
MAX_OPEN = 20  # unfinished uploads at a time, so the volume can't fill up
KEEP_SECONDS = 24 * 60 * 60

_ID = re.compile(r"[0-9a-f]{24}")
_SPACE = re.compile(r"\s+")


def too_large(size: int) -> ValueError:
    return ValueError("The file is too large (more than %.1f MB so far); the limit is %d MB. Nothing was saved."
                      % (int(size / 104857.6) / 10, MAX_FILE // 1048576))


def decode(content: Any) -> bytes:
    """Strict base64 (line breaks are fine): a damaged part must fail here, not become a damaged file."""
    if not isinstance(content, str) or not content.strip():
        raise ValueError("content is empty; it must be the file's bytes as base64. Nothing was saved.")
    text = _SPACE.sub("", content)
    if len(text) % 4:
        raise ValueError("content is not valid base64: its length (%d) is not a multiple of 4, so it was probably "
                         "cut off. Nothing was saved from this call." % len(text))
    try:
        return base64.b64decode(text, validate=True)
    except (binascii.Error, ValueError):
        raise ValueError("content is not valid base64. Send the file's bytes as standard base64, without a "
                         "'data:' prefix. Nothing was saved from this call.")


class UploadStore:
    def __init__(self, root: str):
        self.root = root
        self.lock = threading.RLock()
        self.cleanup()

    def _dir(self, upload_id: str) -> str:
        return os.path.join(self.root, upload_id)

    def _ids(self) -> List[str]:
        return [n for n in os.listdir(self.root) if _ID.fullmatch(n)] if os.path.isdir(self.root) else []

    @staticmethod
    def _write(path: str, data: bytes) -> None:
        fd = os.open(path + ".tmp", os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        os.replace(path + ".tmp", path)

    def cleanup(self) -> None:
        with self.lock:
            for i in self._ids():
                try:
                    old = os.path.getmtime(self._dir(i)) < time.time() - KEEP_SECONDS
                except OSError:
                    continue
                if old:
                    self.discard(i)

    def discard(self, upload_id: str) -> None:
        shutil.rmtree(self._dir(upload_id), ignore_errors=True)

    def start(self, path: str, total: int) -> str:
        with self.lock:
            if len(self._ids()) >= MAX_OPEN:
                raise ValueError("Too many unfinished uploads (%d). They are removed 24 hours after their last part; "
                                 "finish one or try later." % MAX_OPEN)
            upload_id = secrets.token_hex(12)
            os.makedirs(self._dir(upload_id), mode=0o700)
            self._write(os.path.join(self._dir(upload_id), "meta.json"),
                        json.dumps({"path": path, "total": total}).encode())
            return upload_id

    def meta(self, upload_id: str) -> Dict[str, Any]:
        """{path, total}; refuses ids that were not issued here (or are finished or expired)."""
        if _ID.fullmatch(str(upload_id)):
            try:
                with open(os.path.join(self._dir(upload_id), "meta.json"), "rb") as f:
                    return json.load(f)
            except FileNotFoundError:
                pass
        raise ValueError("Unknown upload_id: this upload is already finished, was cancelled, or expired after 24 "
                         "hours. Check with list_folder whether the file is there; if not, start again with part 1 "
                         "and no upload_id.")

    def _parts(self, upload_id: str) -> Dict[int, str]:
        d = self._dir(upload_id)
        return {int(n[:-5]): os.path.join(d, n) for n in os.listdir(d) if re.fullmatch(r"\d+\.part", n)}

    def add(self, upload_id: str, part: int, data: bytes) -> None:
        """Store one part (sending a part again replaces it). Over the size limit, the upload is cancelled."""
        with self.lock:
            size = len(data) + sum(os.path.getsize(p) for n, p in self._parts(upload_id).items() if n != part)
            if size > MAX_FILE:
                self.discard(upload_id)
                raise too_large(size)
            self._write(os.path.join(self._dir(upload_id), "%d.part" % part), data)

    def missing(self, upload_id: str, total: int) -> List[int]:
        have = self._parts(upload_id)
        return [n for n in range(1, total + 1) if n not in have]

    def join(self, upload_id: str, total: int) -> bytes:
        parts = self._parts(upload_id)
        out = []
        for n in range(1, total + 1):
            with open(parts[n], "rb") as f:
                out.append(f.read())
        return b"".join(out)
