# -*- coding: utf-8 -*-
"""Session-independent .pptx -> per-slide PNG renderer for the QA loop.

PowerPoint COM fails in detached/non-interactive agent shells (RPC 0x800706F0 at
Presentations.Open). This path is headless and robust:
    soffice --headless --convert-to pdf   (LibreOffice)
    fitz (PyMuPDF) rasterizes each PDF page -> PNG   (no poppler needed)

Usage:  python _render_lo.py <input.pptx> [--out DIR] [--width 1600]
"""
import argparse, os, shutil, subprocess, sys, glob, time
sys.stdout.reconfigure(encoding="utf-8")

def find_soffice():
    for c in (shutil.which("soffice"), shutil.which("libreoffice"),
              r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if c and os.path.exists(c):
            return c
    raise RuntimeError("soffice not found (install LibreOffice)")

def render(pptx, out_dir=None, width=1600):
    pptx = os.path.abspath(pptx)
    out_dir = os.path.abspath(out_dir or os.path.join(os.path.dirname(pptx), "render"))
    os.makedirs(out_dir, exist_ok=True)
    soffice = find_soffice()
    # Use an isolated user profile so a running LibreOffice instance doesn't block us.
    prof = os.path.join(out_dir, "_louser")
    env = dict(os.environ)
    subprocess.run([soffice, "-env:UserInstallation=file:///" + prof.replace("\\", "/"),
                    "--headless", "--convert-to", "pdf", "--outdir", out_dir, pptx],
                   check=True, env=env, timeout=600)
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
    if not os.path.exists(pdf):
        raise RuntimeError("LibreOffice did not produce a PDF: " + pdf)
    import fitz
    doc = fitz.open(pdf)
    paths = []
    zoom = width / 1280.0  # 16:9 slide is ~13.333in; at 96dpi base ~1280px wide
    for i in range(doc.page_count):
        pg = doc.load_page(i)
        z = width / pg.rect.width
        pix = pg.get_pixmap(matrix=fitz.Matrix(z, z))
        p = os.path.join(out_dir, f"slide-{i+1:02d}.png")
        pix.save(p)
        paths.append(p)
    doc.close()
    return paths

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--out", default=None)
    ap.add_argument("--width", type=int, default=1600)
    a = ap.parse_args()
    t0 = time.time()
    out = render(a.pptx, a.out, a.width)
    print(f"Rendered {len(out)} slide(s) in {time.time()-t0:.1f}s -> {os.path.dirname(out[0]) if out else '?'}")
