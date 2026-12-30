"""OneDrive connector for Claude: entry point.

Environment (fly.toml [env] and Fly.io secrets):
  DATA_DIR              persistent volume (state.json, ms_token.json, audit.log, uploads/, links/), default ./data
  PORT                  default 8080
  PUBLIC_HOST           e.g. onedrive-mcp-12345.fly.dev (requests for other hosts are refused)
  MS_CLIENT_ID          Azure app registration "Application (client) ID" (not secret)
  MS_CLIENT_SECRET      Azure client secret (Fly.io secret)
  CONNECTOR_PASSPHRASE  passphrase for connecting Claude and for /ms/login (Fly.io secret)
  COMMENT_AUTHOR, COMMENT_INITIALS  name shown on Word comments and tracked changes
  APP_FOLDER            how Claude should call the folder, e.g. "Apps/Claude-Files" (shown after /ms/login)

One-time Microsoft sign-in: open https://<PUBLIC_HOST>/ms/login, enter the passphrase, sign in with the
private Microsoft account and allow access to the app folder.
"""

from __future__ import annotations

import os
import secrets
import signal
import sys
import threading
import time
from typing import Any, Dict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import server  # noqa: E402
from graph import Graph, GraphError, NotConnected  # noqa: E402
from tools import TOOLS, AuditLog, Tools, instructions  # noqa: E402

NAME = "OneDrive"


def log(msg: str) -> None:
    print(time.strftime("%H:%M:%S"), msg, flush=True)


def make_ms_routes(graph: Graph, audit: AuditLog, host: str) -> Dict[tuple, Any]:
    pending: Dict[str, float] = {}
    states: Dict[str, tuple] = {}
    hint = "Connect this connector to your private Microsoft account (OneDrive app folder only)."

    def show(h: Any, status: int, msg: str = "", form: bool = False) -> None:
        f = None
        if form:
            req = secrets.token_urlsafe(24)
            pending[req] = time.time() + 600
            f = {"action": "/ms/login", "req": req, "button": "Continue to Microsoft sign-in"}
        h.send(status, server.page("OneDrive connector", msg, f, hint), "text/html")

    def login_get(h: Any) -> None:
        msg = "Already connected. Signing in again replaces the connection." if graph.connected() else ""
        show(h, 200, msg, form=True)

    def login_post(h: Any) -> None:
        form = h.form()
        now = time.time()
        for k in [k for k, v in pending.items() if v < now]:
            del pending[k]
        if pending.pop(form.get("req", ""), None) is None:
            return show(h, 400, "This page has expired. Please try again.", form=True)
        err = h.connector.check_passphrase(form.get("passphrase", ""))
        if err:
            return show(h, 401, err, form=True)
        url, state, verifier = graph.auth_url()
        states[state] = (verifier, now + 600)
        h.send(302, headers={"Location": url})

    def callback(h: Any) -> None:
        q = h.query()
        entry = states.pop(q.get("state", ""), None)
        if not entry or entry[1] < time.time():
            return show(h, 400, "This sign-in has expired or was not started here. Please try again.", form=True)
        if q.get("error"):
            audit.write("ms_login", "connect", "", False, q.get("error", ""))
            return show(h, 400, "Microsoft sign-in was cancelled or refused: %s" % q.get("error_description", q["error"])[:200])
        try:
            graph.redeem(q.get("code", ""), entry[0])
            root = graph.approot()
        except (GraphError, NotConnected) as e:
            audit.write("ms_login", "connect", "", False, str(e)[:200])
            return show(h, 400, "Sign-in failed: %s" % e)
        where = (root.get("parentReference", {}).get("path", "").split("root:")[-1] + "/" + root.get("name", "")).strip("/")
        audit.write("ms_login", "connect", where, True)
        show(h, 200, "Connected. The connector can only use the OneDrive folder '%s'. You can close this page." % where)

    return {("GET", "/ms/login"): login_get, ("POST", "/ms/login"): login_post, ("GET", "/ms/callback"): callback}


def main() -> None:
    data_dir = os.environ.get("DATA_DIR") or os.path.join(HERE, "..", "data")
    os.makedirs(data_dir, mode=0o700, exist_ok=True)
    port = int(os.environ.get("PORT", "8080"))
    host = (os.environ.get("PUBLIC_HOST") or "localhost").strip().lower()
    passphrase = (os.environ.get("CONNECTOR_PASSPHRASE") or "").strip()
    client_id = (os.environ.get("MS_CLIENT_ID") or "").strip()
    client_secret = (os.environ.get("MS_CLIENT_SECRET") or "").strip()
    missing = [n for n, v in (("CONNECTOR_PASSPHRASE", passphrase), ("MS_CLIENT_ID", client_id),
                              ("MS_CLIENT_SECRET", client_secret)) if not v]
    if missing:
        sys.exit("missing settings: %s" % ", ".join(missing))
    scheme = "http" if host.startswith("localhost") else "https"
    graph = Graph(client_id, client_secret, "%s://%s/ms/callback" % (scheme, host),
                  os.path.join(data_dir, "ms_token.json"))
    audit = AuditLog(os.path.join(data_dir, "audit.log"), log)
    tools = Tools(graph, audit, os.environ.get("COMMENT_AUTHOR") or "Claude",
                  os.environ.get("COMMENT_INITIALS") or "C", index_path=os.path.join(data_dir, "textindex.sqlite"),
                  log=log, uploads_dir=os.path.join(data_dir, "uploads"),
                  links_dir=os.path.join(data_dir, "links"), public_url="%s://%s" % (scheme, host))
    connector = server.ConnectorServer(
        name=NAME, instructions=instructions(os.environ.get("APP_FOLDER") or "Apps/<app name>"), tools=TOOLS, call=tools.call,
        state_path=os.path.join(data_dir, "state.json"), port=port, passphrase=passphrase,
        allowed_hosts=(host,), log=log, extra_routes=make_ms_routes(graph, audit, host),
        receive=tools.receive_upload, give=tools.give_download,
        login_hint="Claude wants to use your OneDrive app folder. Enter the connector passphrase.")
    connector.start()
    log("listening on :%d for %s (Microsoft %s)" % (port, host, "connected" if graph.connected() else
                                                    "not connected: open /ms/login"))
    stop = threading.Event()
    for sig in (signal.SIGINT, signal.SIGTERM):
        signal.signal(sig, lambda *_: stop.set())
    stop.wait()
    connector.stop()
    log("stopped")


if __name__ == "__main__":
    main()
