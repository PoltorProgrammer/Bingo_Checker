#!/usr/bin/env python3
"""
Serve the Bingo Checker page locally and open it in the browser.

    python tools/serve.py              # first free port from 8000, opens the browser
    python tools/serve.py --no-browser

Press Ctrl+C (or close the window) to stop. Caching is switched off, so a normal
browser refresh always shows your latest changes.
"""

import argparse
import functools
import http.server
import os
import webbrowser
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


class NoCacheHandler(http.server.SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def log_message(self, format, *args):  # noqa: A002 - keep the console readable
        if self.path.endswith(("/", ".html")) or "tables.json" in self.path:
            super().log_message(format, *args)


class Server(http.server.ThreadingHTTPServer):
    # On Windows SO_REUSEADDR lets a second server bind a port that is already in use,
    # which would silently share it with a forgotten earlier window. Keep it off there.
    allow_reuse_address = os.name != "nt"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--no-browser", action="store_true", help="don't open the browser")
    ap.add_argument("--port", type=int, default=8000, help="first port to try (default 8000)")
    args = ap.parse_args()

    handler = functools.partial(NoCacheHandler, directory=str(ROOT))
    server = None
    for port in range(args.port, args.port + 20):
        try:
            server = Server(("127.0.0.1", port), handler)
            break
        except OSError:
            continue
    if server is None:
        raise SystemExit(f"No free port between {args.port} and {args.port + 19}.")

    url = f"http://localhost:{port}/"
    print(f"Bingo Checker running at {url}", flush=True)
    print("Leave this window open while you use it - close it (or press Ctrl+C) to stop.", flush=True)
    if not args.no_browser:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
