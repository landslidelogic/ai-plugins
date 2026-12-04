#!/usr/bin/env python3
"""Render Claude Design artboards (*.dc.html files) to one PDF, one artboard per page, so they
can go in front of a branded document (brand_docx.py --front-pdf).

Use this only when the person can't export the pages themselves: Claude Design's own
Export > All artboards (.pdf) is exact. This renders the saved files with a local Chrome,
Edge, Brave or Chromium in headless mode.

    python3 design_pages.py PROJECT_DIR [--out pages.pdf]           # every artboard, canvas order
    python3 design_pages.py A.dc.html B.dc.html [--out pages.pdf]   # these, in this order

PROJECT_DIR is the design's `project/` folder (with canvas.json). Each page is checked for
content that runs past the bottom of its artboard, which the PDF would cut off.
Prints a JSON summary as the last line: pdf, pages (file, size, overflow_px), warnings.
"""
import argparse, json, os, re, shutil, subprocess, sys, tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from brand_docx import merge_pdfs, warnings, ASSETS  # noqa: E402

LOGO_A, LOGO_B = "#ea580c", "#1a1a1a"


def find_browser():
    for c in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "microsoft-edge", "msedge", "brave-browser"):
        p = shutil.which(c)
        if p:
            return p
    for p in ("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
              "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
              "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
              "/Applications/Chromium.app/Contents/MacOS/Chromium",
              r"C:\Program Files\Google\Chrome\Application\chrome.exe",
              r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"):
        if os.path.exists(p):
            return p
    return None


def logo_svg(size):
    """LL.LogoMark from the LL Brand Design system: two blocky L's."""
    rects = []
    for x, fill in ((20, LOGO_A), (150, LOGO_B)):
        pts = [(x, y) for y in (20, 55, 90, 125, 160)] + [(x + 35, 160), (x + 70, 160)]
        rects += ['<rect x="%d" y="%d" width="30" height="30" rx="2" fill="%s"/>' % (a, b, fill) for a, b in pts]
    return ('<svg viewBox="15 15 240 180" role="img" aria-label="Landslide Logic" '
            'style="height:%spx;width:auto;display:block">%s</svg>' % (size, "".join(rects)))


def render_vals(src):
    m = re.search(r"renderVals\s*\(\)\s*\{\s*return\s*(\{.*?\})\s*;?\s*\}", src, re.S)
    if not m:
        return {}
    lit = re.sub(r"([{,]\s*)([A-Za-z_$][\w$]*)\s*:", r'\1"\2":', m.group(1)).replace("'", '"')
    try:
        return json.loads(lit)
    except ValueError:
        return {}


def frame_size(src, board):
    m = re.search(r'"\$preview"\s*:\s*\{\s*"width"\s*:\s*(\d+)\s*,\s*"height"\s*:\s*(\d+)', src)
    if m:
        return int(m.group(1)), int(m.group(2))
    if board and board.get("w") and board.get("h"):
        return int(board["w"]), int(board["h"])
    return 816, 1056


def font_faces():
    out = []
    for fam, stem in (("Crimson Pro", "CrimsonPro"), ("Public Sans", "PublicSans")):
        for style, weight, suffix in (("normal", 400, "Regular"), ("normal", 700, "Bold"),
                                      ("italic", 400, "Italic"), ("italic", 700, "BoldItalic")):
            f = ASSETS / "fonts" / ("%s-%s.ttf" % (stem, suffix))
            if f.exists():
                out.append("@font-face{font-family:'%s';font-style:%s;font-weight:%d;src:url('%s')}"
                           % (fam, style, weight, f.as_uri()))
    return "".join(out)


def to_static(path, board):
    """A .dc.html artboard as a plain HTML page the browser can print."""
    src = path.read_text(encoding="utf8")
    w, h = frame_size(src, board)
    vals = render_vals(src)
    m = re.search(r"<x-dc>(.*?)</x-dc>", src, re.S)
    body = m.group(1) if m else re.search(r"<body[^>]*>(.*?)</body>", src, re.S).group(1)
    helmet = ""
    hm = re.search(r"<helmet>(.*?)</helmet>", body, re.S)
    if hm:
        helmet, body = hm.group(1), body.replace(hm.group(0), "")
    body = re.sub(r"\{\{\s*([\w$]+)\s*\}\}", lambda k: str(vals.get(k.group(1), "")), body)

    def imp(mm):
        tag = mm.group(0)
        if "LL.LogoMark" in tag:
            size = re.search(r'size="(\d+)', tag)
            return logo_svg(size.group(1) if size else 24)
        warnings.append("%s: skipped a component this renderer doesn't know: %s" % (path.name, tag[:90]))
        return ""
    body = re.sub(r"<x-import\b[^>]*>(?:</x-import>)?", imp, body)
    css = ""
    for href in re.findall(r'<link[^>]+href="([^"]+\.css)"', src.split("<x-dc>")[0]):
        f = (path.parent / href)
        if f.is_file():
            css += f.read_text(encoding="utf8")
    page = ("@page{size:%dpx %dpx;margin:0}html,body{margin:0;padding:0;width:%dpx;height:%dpx;overflow:hidden;"
            "-webkit-print-color-adjust:exact;print-color-adjust:exact}" % (w, h, w, h))
    html = ('<!doctype html><html><head><meta charset="utf-8"><style>%s%s</style>%s<style>%s</style></head>'
            "<body>%s</body></html>" % (font_faces(), css, helmet, page, body))
    return html, w, h


MEASURE = ('<script>window.addEventListener("load",function(){(document.fonts?document.fonts.ready:Promise.resolve())'
           '.then(function(){var r=document.body.firstElementChild;if(!r)return;r.style.height="auto";'
           'document.body.setAttribute("data-natural-h",Math.ceil(r.scrollHeight));})});</script>')


def browser_cmd(browser, *args):
    cmd = [browser, "--headless=new", "--disable-gpu", "--hide-scrollbars", "--virtual-time-budget=10000"]
    if hasattr(os, "geteuid") and os.geteuid() == 0:
        cmd.append("--no-sandbox")
    return cmd + list(args)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", nargs="+", help="the design's project/ folder, or .dc.html files in page order")
    ap.add_argument("--out", default="design-pages.pdf")
    ap.add_argument("--browser", default=None, help="path to Chrome, Edge, Brave or Chromium")
    a = ap.parse_args()

    boards, files = {}, []
    for i in a.inputs:
        p = Path(i)
        if p.is_dir():
            canvas = json.loads((p / "canvas.json").read_text()) if (p / "canvas.json").exists() else {}
            boards.update(canvas.get("boards", {}))
            order = canvas.get("order") or sorted(f.name for f in p.glob("*.dc.html"))
            files += [p / n for n in order if (p / n).exists()]
        else:
            files.append(p)
            cj = p.parent / "canvas.json"
            if cj.exists():
                boards.update(json.loads(cj.read_text()).get("boards", {}))
    if not files:
        sys.exit("No .dc.html artboards found in " + ", ".join(a.inputs))
    browser = a.browser or find_browser()
    if not browser:
        sys.exit("No Chrome, Edge, Brave or Chromium found. Export the pages from Claude Design instead "
                 "(Export > All artboards, .pdf) and pass that file to brand_docx.py --front-pdf.")

    work = Path(tempfile.mkdtemp(prefix="ll-design-"))
    pdfs, pages = [], []
    for n, f in enumerate(files, 1):
        html, w, h = to_static(f, boards.get(f.name))
        page = work / ("%02d.html" % n)
        page.write_text(html, encoding="utf8")
        probe = work / ("%02d-measure.html" % n)
        probe.write_text(html.replace("overflow:hidden;", "").replace("height:%dpx;" % h, "", 1)
                         .replace("</body>", MEASURE + "</body>"), encoding="utf8")
        dom = subprocess.run(browser_cmd(browser, "--window-size=%d,%d" % (w, h), "--dump-dom", probe.as_uri()),
                             capture_output=True, text=True, timeout=120).stdout
        m = re.search(r'data-natural-h="(\d+)"', dom)
        over = max(0, int(m.group(1)) - h) if m else None
        if over:
            warnings.append("%s runs %dpx past the bottom of its %dx%d artboard; that part is cut off. "
                            "Shorten it in Claude Design." % (f.name, over, w, h))
        out = work / ("%02d.pdf" % n)
        subprocess.run(browser_cmd(browser, "--no-pdf-header-footer", "--print-to-pdf=" + str(out), page.as_uri()),
                       capture_output=True, text=True, timeout=120)
        if not out.exists():
            sys.exit("The browser didn't produce a PDF for " + f.name)
        pdfs.append(out)
        pages.append({"file": f.name, "size": [w, h], "overflow_px": over})
    dest = Path(a.out)
    dest.parent.mkdir(parents=True, exist_ok=True)
    if len(pdfs) == 1:
        shutil.copy2(pdfs[0], dest)
        result = dest
    else:
        result = merge_pdfs(pdfs, dest)
    shutil.rmtree(work, ignore_errors=True)
    print(json.dumps({"pdf": str(result) if result else None, "pages": pages, "warnings": warnings}, ensure_ascii=False))


if __name__ == "__main__":
    main()
