"""Hosted entry point for the same routes served by the local application."""
import os
from email.message import Message
from http import HTTPStatus
from io import BytesIO
from threading import Lock

import app as backend

INITIALIZE = Lock()
STATIC_PATHS = {"/", "/admin", "/analytics.js", "/logo-mariza.png", "/logo-mariza.jpeg"}
DEMO = os.environ.get("COMERCIAL360_DEMO") == "1"
HOSTED_OPEN = os.environ.get("COMERCIAL360_HOSTED_OPEN") == "1"
PRIVATE_HOSTED = os.environ.get("COMERCIAL360_PRIVATE_HOSTED") == "1"
DEMO_ORIGIN = "https://mariza-comercial-360.vercel.app"
DEMO_ADMIN_READS = {"/admin", "/api/catalog", "/api/sellers", "/api/registry-templates"}
DEMO_ADMIN_PREFIXES = ("/api/registry/", "/api/registry-template/")
DEMO_WRITES = {
    "/api/manual", "/api/pending-import", "/api/pending-priorities", "/api/base",
    "/api/price", "/api/seller", "/api/registry-import", "/api/analytics",
    "/api/transfers-sheet-file",
}
HOSTED_WRITES = DEMO_WRITES | {"/api/commercial-upload", "/api/commercial-import"}
HOSTED_LOCAL_ONLY = {"/api/sd2", "/api/refresh", "/api/stock-sync", "/api/stock-source"}


class Request(backend.Handler):
    """Adapt a WSGI request without opening a local HTTP socket."""

    def __init__(self, environ):
        self.command = environ["REQUEST_METHOD"]
        self.path = environ.get("PATH_INFO") or "/"
        # POST handlers dispatch on the URL path. Vercel can retain rewrite
        # parameters in the query string even when PATH_INFO is already correct.
        if self.command == "GET" and environ.get("QUERY_STRING"):
            self.path += "?" + environ["QUERY_STRING"]
        self.headers = Message()
        for name, value in environ.items():
            if name.startswith("HTTP_"):
                self.headers[name[5:].replace("_", "-")] = value
        for name in ("CONTENT_TYPE", "CONTENT_LENGTH"):
            if environ.get(name):
                self.headers[name.replace("_", "-")] = environ[name]
        self.rfile = environ["wsgi.input"]
        self.wfile = BytesIO()
        self.response_headers = []
        self.status = 500

    def send_response(self, code, message=None):
        self.status = code

    def send_header(self, name, value):
        self.response_headers.append((name, value))

    def end_headers(self):
        pass

    def public_mode(self):
        return DEMO or HOSTED_OPEN or PRIVATE_HOSTED or super().public_mode()

    def require_admin(self):
        if DEMO or HOSTED_OPEN:
            path = self.path.split("?", 1)[0]
            if self.command == "GET" and (path in DEMO_ADMIN_READS or path.startswith(DEMO_ADMIN_PREFIXES)):
                return True
            if self.command == "POST" and path in (DEMO_WRITES if DEMO else HOSTED_WRITES):
                return True
        return super().require_admin()

    def write_origin(self):
        if DEMO and self.path in DEMO_WRITES:
            return DEMO_ORIGIN
        origin = super().write_origin()
        if not origin and (HOSTED_OPEN or PRIVATE_HOSTED) and os.environ.get("RAILWAY_PUBLIC_DOMAIN"):
            origin = "https://" + os.environ["RAILWAY_PUBLIC_DOMAIN"]
        return origin

    def import_transfer_sheet(self, data):
        if DEMO:
            return backend.transferencias_google.import_sheet_snapshot(data, publish=backend.STATE.publish_transfers)
        return super().import_transfer_sheet(data)

    def read_request(self):
        if (DEMO or HOSTED_OPEN) and self.path.split("?", 1)[0] == "/api/transfers":
            snapshot = backend.STATE.transfer_snapshot()
            self.respond({"rows": backend.transferencias.logistic_rows(snapshot),
                          "sheet_url": None if DEMO else snapshot.get("sheet_url"), "checked_at": snapshot["checked_at"],
                          "sync_source": snapshot.get("source", "demo"), "queued": 0, "connected": False})
            return
        super().read_request()


def application(environ, start_response):
    request = Request(environ)
    path = request.path.split("?", 1)[0]
    if PRIVATE_HOSTED and not request.admin_allowed():
        request.send_response(401)
        request.send_header("WWW-Authenticate", 'Basic realm="Mariza Comercial 360", charset="UTF-8"')
        request.send_header("Cache-Control", "no-store")
    elif request.command not in {"GET", "POST"}:
        request.respond({"error": "Método não permitido."}, 405)
    elif DEMO and (
        request.command == "POST" and path not in DEMO_WRITES | backend.PUBLIC_EXPORTS
        or path in {"/api/history", "/api/sd2", "/api/stock-source"}
    ):
        request.respond({"error": "Esta rotina fica fora da demonstração."}, 404)
    elif HOSTED_OPEN and (
        path in HOSTED_LOCAL_ONLY | {"/api/history"}
        or request.command == "POST" and path not in HOSTED_WRITES | backend.PUBLIC_EXPORTS
    ):
        request.respond({"error": "Rotina indisponível nesta implantação."}, 404)
    else:
        if os.environ.get("VERCEL") and path in HOSTED_LOCAL_ONLY:
            # These routes belong to the deferred local SD2 or stock connection workflow.
            request.respond({"error": "Rotina disponível na instalação local."}, 404)
        else:
            try:
                if not (request.command == "GET" and path in STATIC_PATHS) and not hasattr(backend, "STATE"):
                    with INITIALIZE:
                        if not hasattr(backend, "STATE"):
                            initialize()
                getattr(request, f"do_{request.command}")()
            except (ValueError, OSError) as error:
                request.respond({"error": str(error)}, 503)
    body = request.wfile.getvalue()
    if DEMO and path in {"/", "/admin"} and request.status == 200:
        body = body.replace(b'<body class="public-view">', b'<body class="public-view demo-open">', 1)
        body = body.replace(b"<body>", b'<body class="public-view demo-open" data-start-tab="admin">', 1)
        banner = ('<div style="position:fixed;right:20px;bottom:15px;z-index:1000;'
                  'background:#651e23;color:white;padding:8px 12px;border-radius:6px">'
                  'Demonstração · use apenas dados fictícios · alterações temporárias</div>').encode()
        body = body.replace(b"</body>", banner + b"</body>", 1)
    elif HOSTED_OPEN and path in {"/", "/admin"} and request.status == 200:
        body = body.replace(b'<body class="public-view">', b'<body class="hosted-open">', 1)
        body = body.replace(b"<body>", b'<body class="hosted-open" data-start-tab="admin">', 1)
    start_response(f"{request.status} {HTTPStatus(request.status).phrase}", request.response_headers)
    return [body]


def initialize():
    if DEMO:
        from demo import demo_state
        backend.STATE = demo_state()
        return
    if (HOSTED_OPEN or PRIVATE_HOSTED or os.environ.get("VERCEL")) and not (
        os.environ.get("COMERCIAL360_SUPABASE_URL")
        and os.environ.get("COMERCIAL360_SUPABASE_SECRET_KEY")
        and all(os.environ.get(f"COMERCIAL360_{name}_ONLINE") == "1"
                for name in ("ADMIN", "STOCK", "TRANSFERS", "HISTORY"))
    ):
        raise ValueError("O armazenamento de produção ainda não foi configurado.")
    backend.STATE = backend.State()
