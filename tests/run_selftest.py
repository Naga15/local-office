"""Run each app's built-in self-test (?selftest=1) in Chromium, Firefox and WebKit.

    python build.py && python tests/run_selftest.py [docs|sheets|slides ...] [--engine chromium]

The pages are served from dist/ on 127.0.0.1 only. The page's privacy lock blocks every other connection.
"""
import functools, http.server, pathlib, sys, threading, time
from playwright.sync_api import sync_playwright

DIST = pathlib.Path(__file__).resolve().parent.parent / "dist"
FILES = {"docs": "Local-Docs.html", "sheets": "Local-Sheets.html", "slides": "Local-Slides.html"}

class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a):
        pass

def serve():
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), functools.partial(Quiet, directory=str(DIST)))
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv

def run(apps, engines):
    srv = serve()
    port = srv.server_address[1]
    failed = False
    with sync_playwright() as pw:
        for engine in engines:
            browser = getattr(pw, engine).launch()
            for app in apps:
                if not (DIST / FILES[app]).exists():
                    continue
                page = browser.new_page()
                errors = []
                page.on("pageerror", lambda e: errors.append(str(e)))
                page.goto(f"http://127.0.0.1:{port}/{FILES[app]}?selftest=1")
                text, deadline = "", time.time() + 120
                while time.time() < deadline:
                    try:
                        text = page.locator("#selftest").inner_text(timeout=2000)
                    except Exception:
                        text = ""
                    if "SELFTEST DONE" in text:
                        break
                    time.sleep(0.3)
                summary = text.strip().splitlines()[-1] if text.strip() else "no output"
                bad = [l for l in text.splitlines() if l.startswith("FAIL")]
                if errors:
                    bad += ["PAGE ERROR " + e for e in errors]
                ok = "SELFTEST DONE" in text and not bad
                failed |= not ok
                print(f"[{engine:8}] {app:6} {'OK  ' if ok else 'FAIL'} {summary}")
                for l in bad:
                    print("           ", l[:600])
                page.close()
            browser.close()
    srv.shutdown()
    return 0 if not failed else 1

if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    engines = ["chromium", "firefox", "webkit"]
    if "--engine" in sys.argv:
        engines = [sys.argv[sys.argv.index("--engine") + 1]]
        args = [a for a in args if a not in engines]
    sys.exit(run([a for a in args if a in FILES] or list(FILES), engines))
