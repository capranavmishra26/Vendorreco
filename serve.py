"""Serve the Vendor Reco app on http://localhost:8765 and open it in Chrome.

Only this computer can reach it (bound to 127.0.0.1). Close this window to stop it.
Once installed from Chrome, the app also opens without this server (offline copy).
"""
import http.server, functools, os, socket, subprocess, sys, webbrowser

PORT = 8765
APP_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "app")
URL = f"http://localhost:{PORT}/"

TYPES = {".js": "text/javascript", ".mjs": "text/javascript", ".webmanifest": "application/manifest+json",
         ".json": "application/json", ".html": "text/html", ".css": "text/css", ".png": "image/png", ".svg": "image/svg+xml"}


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, **TYPES}

    def end_headers(self):
        self.send_header("Cache-Control", "no-cache")
        super().end_headers()

    def log_message(self, *args):
        pass


def open_chrome():
    candidates = [os.path.expandvars(p) for p in (
        r"%ProgramFiles%\Google\Chrome\Application\chrome.exe",
        r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe",
        r"%LocalAppData%\Google\Chrome\Application\chrome.exe")]
    for c in candidates:
        if os.path.exists(c):
            subprocess.Popen([c, URL])
            return
    webbrowser.open(URL)


def port_busy():
    with socket.socket() as s:
        return s.connect_ex(("127.0.0.1", PORT)) == 0


if __name__ == "__main__":
    if port_busy():
        print(f"Vendor Reco is already running at {URL}")
        open_chrome()
        sys.exit(0)
    server = http.server.ThreadingHTTPServer(("127.0.0.1", PORT), functools.partial(Handler, directory=APP_DIR))
    print(f"Vendor Reco running at {URL}  (close this window to stop)")
    open_chrome()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
