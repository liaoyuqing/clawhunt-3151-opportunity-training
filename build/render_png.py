# -*- coding: utf-8 -*-
"""Render wireframes/*.svg to deck/assets/*.png.

Primary renderer: Microsoft Edge (headless) so system CJK fonts are used.
Fallback: PyMuPDF, which embeds its own CJK fallback font (serif look).
Run:  python build/render_png.py
"""
import pathlib, shutil, subprocess, sys

ROOT = pathlib.Path(__file__).resolve().parents[1]
SRC = ROOT / "wireframes"
OUT = ROOT / "deck" / "assets"
W, H = 1200, 750
SCALE = 2

EDGE_CANDIDATES = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
]


def find_browser():
    for p in EDGE_CANDIDATES:
        if pathlib.Path(p).exists():
            return p
    for name in ("msedge", "chrome", "google-chrome", "chromium"):
        found = shutil.which(name)
        if found:
            return found
    return None


def render_browser(browser, svg, png):
    cmd = [browser, "--headless=new", "--disable-gpu", "--hide-scrollbars",
           f"--force-device-scale-factor={SCALE}", f"--window-size={W},{H}",
           f"--screenshot={png}", svg.as_uri()]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=90)
    return png.exists() and png.stat().st_size > 10000


def render_pymupdf(svg, png):
    import pymupdf
    doc = pymupdf.open(str(svg))
    doc[0].get_pixmap(dpi=144).save(str(png))
    return png.exists()


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    browser = find_browser()
    ok = True
    for svg in sorted(SRC.glob("*.svg")):
        png = OUT / (svg.stem + ".png")
        done = False
        if browser:
            done = render_browser(browser, svg, png)
        if not done:
            print("browser render failed or missing, falling back to PyMuPDF:", svg.name)
            done = render_pymupdf(svg, png)
        print(("ok   " if done else "FAIL ") + str(png.relative_to(ROOT)), png.stat().st_size if png.exists() else 0)
        ok = ok and done
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()