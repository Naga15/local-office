"""Build each app into one self-contained HTML file in dist/.

Every app page (docs/docs.html, sheets/sheets.html, slides/slides.html) marks the shared files with
/*@include path*/ comments; this script pastes those files in. Nothing is loaded from anywhere at run time.

    python build.py            build all apps
    python build.py docs       build one app
"""
import pathlib, re, sys

root = pathlib.Path(__file__).parent
APPS = {
    "docs": ("docs/docs.html", "Local-Docs.html"),
    "sheets": ("sheets/sheets.html", "Local-Sheets.html"),
    "slides": ("slides/slides.html", "Local-Slides.html"),
}

def include(match):
    path = root / match.group(1)
    text = path.read_text(encoding="utf-8")
    # keep the browser from ending the surrounding <script>/<style> tag early
    return text.replace("</script", r"<\/script").replace("</style", r"<\/style")

def build(app):
    src, out_name = APPS[app]
    src_path = root / src
    if not src_path.exists():
        return None
    html = src_path.read_text(encoding="utf-8")
    out, n = re.subn(r"/\*@include ([\w./-]+)\*/", include, html)
    assert n >= 2, f"{src}: expected the shared includes"
    assert "<script src=" not in out and "@import" not in out, f"{src}: must stay one self-contained file"
    assert "connect-src 'none'" in out, f"{src}: privacy lock missing"
    dist = root / "dist"
    dist.mkdir(exist_ok=True)
    target = dist / out_name
    target.write_text(out, encoding="utf-8", newline="\n")
    print(f"{target}  {target.stat().st_size / 1e3:.0f} KB")
    return target

if __name__ == "__main__":
    for app in (sys.argv[1:] or APPS):
        build(app)
