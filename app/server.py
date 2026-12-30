"""MCP server (Streamable HTTP, stateless JSON) with a built-in single-user OAuth 2.1 server.

Adapted from the Anki connector (github.com/noamschank/anki-mcp, anki-addon/claude_connector/server.py):
same login flow (Claude registers itself, the user types a passphrase once, tokens are stored only as
SHA-256 hashes in a file only this process can read). Standard library only.

The tools are passed in (see tools.py), so this module knows nothing about OneDrive.
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import html
import json
import os
import re
import secrets
import socket
import threading
import time
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Callable, Dict, List, Optional
from urllib.parse import parse_qs, quote, urlencode, urlparse

VERSION = "1.0.0"
SCOPE = "onedrive"
ACCESS_TTL = 60 * 60
REFRESH_TTL = 90 * 24 * 60 * 60
CODE_TTL = 5 * 60
PENDING_TTL = 10 * 60
MAX_BODY = 4 * 1024 * 1024  # new files are sent as tool arguments
MAX_CLIENTS = 20
MAX_FAILURES = 5
LOCK_WINDOW = 15 * 60
ALLOWED_REDIRECTS = {
    "https://claude.ai/api/mcp/auth_callback",
    "https://claude.com/api/mcp/auth_callback",
}
PROTOCOL_VERSIONS = ["2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05"]


def _h(token: str) -> str:
    return hashlib.sha256(token.encode()).hexdigest()


# --------------------------------------------------------------------------- storage


class State:
    """JSON file with the passphrase, registered clients, hashed tokens and recent failed logins."""

    def __init__(self, path: str):
        self.path = path
        self.lock = threading.RLock()
        self.data: Dict[str, Any] = {"passphrase": None, "clients": {}, "access": {}, "refresh": {}, "failures": []}
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                self.data.update(json.load(f))
        self.data.setdefault("failures", [])

    def save(self) -> None:
        with self.lock:
            now = time.time()
            for kind in ("access", "refresh"):
                self.data[kind] = {k: v for k, v in self.data[kind].items() if v["expires_at"] > now}
            self.data["failures"] = [t for t in self.data["failures"] if t > now - LOCK_WINDOW]
            os.makedirs(os.path.dirname(self.path), exist_ok=True)
            tmp = self.path + ".tmp"
            fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(self.data, f, indent=1)
            os.replace(tmp, self.path)

    def set_passphrase(self, passphrase: str) -> None:
        """A new passphrase signs out every existing connection."""
        with self.lock:
            if self.data.get("passphrase") != passphrase:
                self.data.update(passphrase=passphrase, clients={}, access={}, refresh={})
                self.save()


# --------------------------------------------------------------------------- server


class ConnectorServer:
    def __init__(self, *, name: str, instructions: str, tools: List[dict],
                 call: Callable[[str, dict], Any], state_path: str, port: int, passphrase: str,
                 bind: str = "0.0.0.0", allowed_hosts: tuple = (), log: Callable[[str], None] = print,
                 extra_routes: Optional[dict] = None, login_hint: str = "",
                 receive: Optional[Callable[[str, Optional[int], Callable[[int], bytes]], tuple]] = None,
                 give: Optional[Callable[[str], tuple]] = None):
        if len(passphrase) < 16:
            raise ValueError("CONNECTOR_PASSPHRASE must be at least 16 characters")
        self.name = name
        self.instructions = instructions
        self.tools = tools
        self.tool_names = {t["name"] for t in tools}
        self.call = call
        self.bind = bind
        self.allowed_hosts = tuple(h.lower() for h in allowed_hosts)
        self.extra_routes = extra_routes or {}
        self.login_hint = login_hint
        self.give = give        # GET /download/<one-time token>: token -> (status, reply or bytes, file name)
        self.receive = receive  # PUT /upload/<one-time token>: (token, length, read) -> (status, reply)
        self.state = State(state_path)
        self.state.set_passphrase(passphrase)
        self.port = port
        self.log = log
        self.pending: Dict[str, dict] = {}
        self.codes: Dict[str, dict] = {}
        self.httpd: Optional[ThreadingHTTPServer] = None

    # ---- lifecycle
    def start(self) -> None:
        server = self

        class Handler(_Handler):
            connector = server

        self.httpd = ThreadingHTTPServer((self.bind, self.port), Handler)
        self.httpd.daemon_threads = True
        threading.Thread(target=self.httpd.serve_forever, name="connector", daemon=True).start()

    def stop(self) -> None:
        if self.httpd:
            self.httpd.shutdown()
            self.httpd.server_close()
            self.httpd = None

    # ---- passphrase (shared by Claude's login and the Microsoft sign-in page)
    def check_passphrase(self, given: str) -> Optional[str]:
        """None if correct, otherwise an error message. Counts failures across restarts."""
        st = self.state
        with st.lock:
            now = time.time()
            st.data["failures"] = [t for t in st.data["failures"] if t > now - LOCK_WINDOW]
            if len(st.data["failures"]) >= MAX_FAILURES:
                return "Too many failed attempts. Please wait 15 minutes."
            if hmac.compare_digest(given.strip().encode(), st.data["passphrase"].encode()):
                return None
            st.data["failures"].append(now)
            st.save()
            self.log("login: wrong passphrase")
            return "Wrong passphrase."

    # ---- OAuth helpers
    def _client(self, client_id: str) -> Optional[dict]:
        return self.state.data["clients"].get(client_id)

    def _issue(self, client_id: str, resource: Optional[str]) -> dict:
        now = time.time()
        access, refresh = secrets.token_urlsafe(32), secrets.token_urlsafe(48)
        with self.state.lock:
            self.state.data["access"][_h(access)] = {"client_id": client_id, "expires_at": now + ACCESS_TTL,
                                                     "refresh": _h(refresh), "resource": resource}
            self.state.data["refresh"][_h(refresh)] = {"client_id": client_id, "expires_at": now + REFRESH_TTL,
                                                       "resource": resource}
            self.state.save()
        return {"access_token": access, "token_type": "Bearer", "expires_in": ACCESS_TTL,
                "refresh_token": refresh, "scope": SCOPE}

    def valid_access(self, token: str) -> bool:
        raw = self.state.data["access"].get(_h(token))
        return bool(raw and raw["expires_at"] > time.time())


class _Handler(BaseHTTPRequestHandler):
    connector: ConnectorServer
    server_version = "OneDriveConnector/" + VERSION
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt: str, *args: Any) -> None:
        msg = fmt % args
        if "/mcp" in msg or "/health" in msg:  # tool calls are logged separately, with more detail
            return
        msg = re.sub(r"/(upload|download)/[^\s\"']+", r"/\1/(hidden)", msg)  # the token is the whole secret of a link
        self.connector.log("http %s" % msg.split("?")[0])

    # ---- plumbing
    @property
    def host(self) -> str:
        return (self.headers.get("Host") or "").strip().lower()

    def host_allowed(self) -> bool:
        h = self.host.rsplit(":", 1)[0] if not self.host.startswith("[") else self.host
        return h in ("127.0.0.1", "localhost") or h in self.connector.allowed_hosts

    @property
    def base(self) -> str:
        local = self.host.startswith(("127.0.0.1", "localhost"))
        return ("http://" if local else "https://") + self.host

    def body(self) -> bytes:
        return self._body

    def form(self) -> Dict[str, str]:
        return {k: v[0] for k, v in parse_qs(self.body().decode()).items()}

    def query(self) -> Dict[str, str]:
        return {k: v[0] for k, v in parse_qs(urlparse(self.path).query).items()}

    def _read_body(self) -> None:
        self._body = b""
        if (self.headers.get("Transfer-Encoding") or "").lower() == "chunked":
            self.close_connection = True
            raise ValueError("chunked bodies are not supported")
        n = int(self.headers.get("Content-Length") or 0)
        if n > MAX_BODY:
            self.close_connection = True
            raise ValueError("body too large")
        self._body = self.rfile.read(n) if n else b""

    def send(self, status: int, payload: Any = None, ctype: str = "application/json",
             headers: Optional[Dict[str, str]] = None) -> None:
        if payload is None:
            data = b""
        elif isinstance(payload, (bytes, str)):
            data = payload.encode() if isinstance(payload, str) else payload
        else:
            data = json.dumps(payload, ensure_ascii=False).encode()
        self.send_response(status)
        if data:
            self.send_header("Content-Type", ctype + ("; charset=utf-8" if "charset" not in ctype else ""))
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        if ctype.startswith("text/html"):
            # form-action also governs where a form's redirect may go: Claude (after /login) and
            # Microsoft's sign-in (after /ms/login).
            self.send_header("Content-Security-Policy", "default-src 'none'; style-src 'unsafe-inline'; "
                                                        "form-action 'self' https://claude.ai https://claude.com "
                                                        "https://login.microsoftonline.com https://login.live.com; "
                                                        "frame-ancestors 'none'")
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if data:
            self.wfile.write(data)

    def page(self, status: int, message: str = "", form: Optional[dict] = None) -> None:
        self.send(status, page(self.connector.name, message, form, self.connector.login_hint), "text/html")

    def oauth_error(self, error: str, desc: str = "", status: int = 400) -> None:
        self.send(status, {"error": error, "error_description": desc})

    # ---- dispatch
    def do_GET(self) -> None:
        self._dispatch("GET")

    def do_POST(self) -> None:
        self._dispatch("POST")

    def do_DELETE(self) -> None:
        self._dispatch("DELETE")

    def do_PUT(self) -> None:
        """Only for one-time upload links. The link is checked before any of the file is accepted."""
        self.close_connection = True
        path = urlparse(self.path).path
        status, reply = 404, {"error": "not found"}
        self.unread = True
        try:
            if not self.host_allowed():
                status, reply = 421, {"error": "misdirected_request"}
            elif self.connector.receive and path.startswith("/upload/"):
                self.connection.settimeout(60)
                n = self.headers.get("Content-Length") or ""
                status, reply = self.connector.receive(path[len("/upload/"):], int(n) if n.isdecimal() else None,
                                                       self._read_upload)
        except OSError as e:
            self.connector.log("upload interrupted: %s" % e.__class__.__name__)
            return
        except Exception as e:  # never leak a traceback to the network
            self.connector.log("error: %r" % (e,))
            status, reply = 500, {"error": "server_error"}
        self.send(status, reply, headers={"Connection": "close"})
        if self.unread:
            self._linger()

    def _read_upload(self, n: int) -> bytes:
        self.unread = False
        return self.rfile.read(n)

    def _linger(self) -> None:
        """Throw away what the client is still sending for a moment; closing at once would reset the
        connection and hide the error message from it."""
        try:
            self.wfile.flush()
            self.connection.shutdown(socket.SHUT_WR)
            self.connection.settimeout(1)
            end = time.time() + 5
            while time.time() < end and self.connection.recv(65536):
                pass
        except OSError:
            pass

    def do_OPTIONS(self) -> None:
        try:
            self._read_body()
        except ValueError:
            pass
        self.send(204, headers={"Allow": "GET, POST, OPTIONS"})

    def _dispatch(self, method: str) -> None:
        try:
            path = urlparse(self.path).path
            self._read_body()
            if path == "/health":  # Fly.io's health check uses the machine's internal address
                return self.health()
            if not self.host_allowed():
                return self.send(421, {"error": "misdirected_request"})
            routes = {
                ("GET", "/health"): self.health,
                ("GET", "/.well-known/oauth-protected-resource"): self.resource_metadata,
                ("GET", "/.well-known/oauth-protected-resource/mcp"): self.resource_metadata,
                ("GET", "/.well-known/oauth-authorization-server"): self.as_metadata,
                ("GET", "/.well-known/oauth-authorization-server/mcp"): self.as_metadata,
                ("POST", "/register"): self.register,
                ("GET", "/authorize"): self.authorize,
                ("POST", "/login"): self.login,
                ("POST", "/token"): self.token,
                ("POST", "/revoke"): self.revoke,
                ("POST", "/mcp"): self.mcp,
            }
            handler = routes.get((method, path))
            if not handler and (method, path) in self.connector.extra_routes:
                extra = self.connector.extra_routes[(method, path)]
                handler = lambda: extra(self)  # noqa: E731
            if handler:
                return handler()
            if method == "GET" and self.connector.give and path.startswith("/download/"):
                status, reply, name = self.connector.give(path[len("/download/"):])
                return self.send(status, reply, "application/octet-stream" if name else "application/json", {
                    "Content-Disposition": "attachment; filename*=UTF-8''" + quote(name, safe="")} if name else None)
            if path == "/mcp":
                return self.send(405, {"error": "method not allowed"}, headers={"Allow": "POST"})
            self.send(404, {"error": "not found"})
        except ValueError as e:
            self.send(400, {"error": "invalid_request", "error_description": str(e)})
        except Exception as e:  # never leak a traceback to the network
            self.connector.log("error: %r" % (e,))
            self.send(500, {"error": "server_error"})

    # ---- endpoints
    def health(self) -> None:
        self.send(200, {"ok": True})

    def resource_metadata(self) -> None:
        self.send(200, {"resource": self.base + "/mcp", "authorization_servers": [self.base],
                        "scopes_supported": [SCOPE], "bearer_methods_supported": ["header"]})

    def as_metadata(self) -> None:
        b = self.base
        self.send(200, {
            "issuer": b,
            "authorization_endpoint": b + "/authorize",
            "token_endpoint": b + "/token",
            "registration_endpoint": b + "/register",
            "revocation_endpoint": b + "/revoke",
            "scopes_supported": [SCOPE],
            "response_types_supported": ["code"],
            "grant_types_supported": ["authorization_code", "refresh_token"],
            "code_challenge_methods_supported": ["S256"],
            "token_endpoint_auth_methods_supported": ["client_secret_post", "client_secret_basic", "none"],
        })

    def register(self) -> None:
        try:
            meta = json.loads(self.body() or b"{}")
        except json.JSONDecodeError:
            return self.oauth_error("invalid_client_metadata", "body must be JSON")
        uris = meta.get("redirect_uris") or []
        if not uris or not set(uris) <= ALLOWED_REDIRECTS:
            return self.oauth_error("invalid_redirect_uri", "This server only accepts Claude as a client.")
        method = meta.get("token_endpoint_auth_method") or "client_secret_post"
        if method not in ("client_secret_post", "client_secret_basic", "none"):
            return self.oauth_error("invalid_client_metadata", "unsupported token_endpoint_auth_method")
        st = self.connector.state
        with st.lock:
            if len(st.data["clients"]) >= MAX_CLIENTS:  # oldest out
                oldest = min(st.data["clients"], key=lambda k: st.data["clients"][k]["client_id_issued_at"])
                del st.data["clients"][oldest]
            client = {
                "client_id": str(uuid.uuid4()),
                "client_id_issued_at": int(time.time()),
                "redirect_uris": uris,
                "token_endpoint_auth_method": method,
                "grant_types": ["authorization_code", "refresh_token"],
                "response_types": ["code"],
                "client_name": str(meta.get("client_name") or "")[:100],
                "scope": SCOPE,
            }
            if method != "none":
                client["client_secret"] = secrets.token_hex(32)
                client["client_secret_expires_at"] = 0
            st.data["clients"][client["client_id"]] = client
            st.save()
        self.send(201, client)

    def authorize(self) -> None:
        q = self.query()
        client = self.connector._client(q.get("client_id", ""))
        redirect = q.get("redirect_uri") or (client["redirect_uris"][0] if client and len(client["redirect_uris"]) == 1 else "")
        if not client or redirect not in client["redirect_uris"]:
            return self.page(400, "Unknown client or redirect address.")

        def back(error: str) -> None:
            loc = redirect + "?" + urlencode({k: v for k, v in {"error": error, "state": q.get("state")}.items() if v})
            self.send(302, headers={"Location": loc})

        if q.get("response_type") != "code":
            return back("unsupported_response_type")
        if not q.get("code_challenge") or q.get("code_challenge_method") != "S256":
            return back("invalid_request")
        c = self.connector
        now = time.time()
        c.pending = {k: v for k, v in c.pending.items() if v["expires_at"] > now}
        req = secrets.token_urlsafe(24)
        c.pending[req] = {"client_id": client["client_id"], "redirect_uri": redirect, "state": q.get("state"),
                          "code_challenge": q["code_challenge"], "resource": q.get("resource"),
                          "expires_at": now + PENDING_TTL}
        self.page(200, form={"action": "/login", "req": req, "button": "Allow Claude access"})

    def login(self) -> None:
        form = self.form()
        c = self.connector
        p = c.pending.get(form.get("req", ""))
        if not p or p["expires_at"] < time.time():
            return self.page(400, "This link has expired. Please start the connection in Claude again.")
        err = c.check_passphrase(form.get("passphrase", ""))
        if err:
            return self.page(401 if "Wrong" in err else 429, err,
                             form={"action": "/login", "req": form["req"], "button": "Allow Claude access"})
        del c.pending[form["req"]]
        code = secrets.token_urlsafe(32)
        c.codes[code] = {**p, "expires_at": time.time() + CODE_TTL}
        c.log("login: Claude connected")
        loc = p["redirect_uri"] + "?" + urlencode({k: v for k, v in {"code": code, "state": p["state"]}.items() if v})
        self.send(302, headers={"Location": loc})

    def _authenticate_client(self, form: Dict[str, str]) -> Optional[dict]:
        cid, secret = form.get("client_id"), form.get("client_secret")
        auth = self.headers.get("Authorization") or ""
        if auth.lower().startswith("basic "):
            try:
                cid, secret = base64.b64decode(auth[6:]).decode().split(":", 1)
            except Exception:
                return None
        client = self.connector._client(cid or "")
        if not client:
            return None
        if client["token_endpoint_auth_method"] == "none":
            return client
        if secret and hmac.compare_digest(secret, client.get("client_secret", "")):
            return client
        return None

    def token(self) -> None:
        form = self.form()
        client = self._authenticate_client(form)
        if not client:
            return self.oauth_error("invalid_client", "client authentication failed", 401)
        c, grant = self.connector, form.get("grant_type")
        if grant == "authorization_code":
            code = c.codes.pop(form.get("code", ""), None)
            if not code or code["expires_at"] < time.time() or code["client_id"] != client["client_id"]:
                return self.oauth_error("invalid_grant", "invalid or expired code")
            if form.get("redirect_uri") and form["redirect_uri"] != code["redirect_uri"]:
                return self.oauth_error("invalid_grant", "redirect_uri mismatch")
            verifier = form.get("code_verifier", "")
            challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
            if not verifier or not hmac.compare_digest(challenge, code["code_challenge"]):
                return self.oauth_error("invalid_grant", "PKCE verification failed")
            return self.send(200, c._issue(client["client_id"], code.get("resource")))
        if grant == "refresh_token":
            st, h = c.state, _h(form.get("refresh_token", ""))
            with st.lock:
                raw = st.data["refresh"].pop(h, None)
                if not raw or raw["expires_at"] < time.time() or raw["client_id"] != client["client_id"]:
                    st.save()
                    return self.oauth_error("invalid_grant", "invalid refresh token")
                st.data["access"] = {k: v for k, v in st.data["access"].items() if v.get("refresh") != h}
            return self.send(200, c._issue(client["client_id"], raw.get("resource")))
        self.oauth_error("unsupported_grant_type")

    def revoke(self) -> None:
        form = self.form()
        if not self._authenticate_client(form):
            return self.oauth_error("invalid_client", "client authentication failed", 401)
        st, h = self.connector.state, _h(form.get("token", ""))
        with st.lock:
            raw = st.data["access"].pop(h, None)
            if raw:
                st.data["refresh"].pop(raw.get("refresh"), None)
            if st.data["refresh"].pop(h, None):
                st.data["access"] = {k: v for k, v in st.data["access"].items() if v.get("refresh") != h}
            st.save()
        self.send(200, {})

    # ---- MCP
    def mcp(self) -> None:
        auth = self.headers.get("Authorization") or ""
        if not (auth.lower().startswith("bearer ") and self.connector.valid_access(auth[7:].strip())):
            meta = self.base + "/.well-known/oauth-protected-resource/mcp"
            return self.send(401, {"error": "invalid_token"}, headers={
                "WWW-Authenticate": 'Bearer error="invalid_token", resource_metadata="%s", scope="%s"' % (meta, SCOPE)})
        try:
            msg = json.loads(self.body())
        except json.JSONDecodeError:
            return self.send(400, _rpc_error(None, -32700, "Parse error"))
        batch = isinstance(msg, list)
        replies = [r for r in (self.rpc(m) for m in (msg if batch else [msg])) if r is not None]
        if not replies:
            return self.send(202)
        self.send(200, replies if batch else replies[0])

    def rpc(self, m: Any) -> Optional[dict]:
        if not isinstance(m, dict) or m.get("jsonrpc") != "2.0" or "method" not in m:
            return _rpc_error(m.get("id") if isinstance(m, dict) else None, -32600, "Invalid Request")
        mid, method, params = m.get("id"), m["method"], m.get("params") or {}
        if "id" not in m:  # notification
            return None
        c = self.connector
        if method == "initialize":
            asked = params.get("protocolVersion")
            return _rpc_ok(mid, {
                "protocolVersion": asked if asked in PROTOCOL_VERSIONS else PROTOCOL_VERSIONS[0],
                "capabilities": {"tools": {"listChanged": False}},
                "serverInfo": {"name": c.name, "version": VERSION},
                "instructions": c.instructions,
            })
        if method == "ping":
            return _rpc_ok(mid, {})
        if method == "tools/list":
            return _rpc_ok(mid, {"tools": c.tools})
        if method == "tools/call":
            name, args = params.get("name"), params.get("arguments") or {}
            if name not in c.tool_names:
                return _rpc_error(mid, -32602, "Unknown tool: %s" % name)
            try:
                result = c.call(name, args)
            except TypeError as e:
                result = {"error": "Invalid arguments: %s" % e}
            except Exception as e:
                c.log("tool %s crashed: %r" % (name, e))
                result = {"error": str(e) or e.__class__.__name__}
            extra: List[dict] = []
            if isinstance(result, dict) and "_content" in result:
                extra = result.pop("_content")
            is_error = isinstance(result, dict) and "error" in result
            content = [{"type": "text", "text": json.dumps(result, ensure_ascii=False, indent=1)}] + extra
            reply: Dict[str, Any] = {"content": content, "isError": is_error}
            if not extra:
                reply["structuredContent"] = result
            return _rpc_ok(mid, reply)
        return _rpc_error(mid, -32601, "Method not found: %s" % method)


def _rpc_ok(mid: Any, result: Any) -> dict:
    return {"jsonrpc": "2.0", "id": mid, "result": result}


def _rpc_error(mid: Any, code: int, message: str) -> dict:
    return {"jsonrpc": "2.0", "id": mid, "error": {"code": code, "message": message}}


def page(title: str, message: str = "", form: Optional[dict] = None, hint: str = "") -> str:
    msg = '<p class="msg">%s</p>' % html.escape(message) if message else ""
    body = ""
    if form:
        body = """
<form method="post" action="%s">
  <input type="hidden" name="req" value="%s">
  <label for="p">Passphrase</label>
  <input id="p" type="password" name="passphrase" autocomplete="current-password" autocapitalize="none" autofocus required>
  <button type="submit">%s</button>
</form>""" % (html.escape(form["action"]), html.escape(form["req"]), html.escape(form["button"]))
    return """<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>%s</title>
<style>
:root{color-scheme:light dark}body{font:16px system-ui,sans-serif;max-width:26rem;margin:12vh auto;padding:0 16px}
h1{font-size:1.3rem}label{display:block;margin:1rem 0 .3rem}input[type=password]{width:100%%;padding:.6rem;font-size:1rem;box-sizing:border-box}
button{margin-top:1rem;width:100%%;padding:.7rem;font-size:1rem;cursor:pointer}.msg{color:#c33}
</style></head><body><h1>%s</h1><p>%s</p>%s%s</body></html>""" % (
        html.escape(title), html.escape(title), html.escape(hint), msg, body)
