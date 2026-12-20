#!/usr/bin/env python3
"""
Verify that live URLs are truly embedded (as real hyperlinks) in the
processed documents. Complements scripts/embed_live_urls.py.

Usage (from repo root):  python scripts/verify_embedded.py
Env: OUT_DIR (default processed/), HUB_LIVE (default GitHub Pages URL)
"""
import os
import sys

from pptx import Presentation
from pptx.oxml.ns import qn as pptx_qn
import fitz
import docx
from docx.oxml.ns import qn as docx_qn

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ.get("OUT_DIR", os.path.join(REPO, "processed"))
HUB_LIVE = os.environ.get(
    "HUB_LIVE", "https://moniruzjaman.github.io/training-hub-v1/")

EXPECTED = ["pesticide.krishiai.live", "cabi.krishiai.live",
            "fertilizer-handbook-2024", "nursery-guidelines-2008",
            "moniruzjaman.github.io/training-hub-v1", "pesticideact2018.vercel.app"]

REPORT = {"checked": 0, "missing": 0}


def path(name):
    return os.path.join(OUT, name)


def report(name, found):
    REPORT["checked"] += 1
    missing = [e for e in EXPECTED if not any(e in u for u in found)]
    if missing:
        REPORT["missing"] += 1
    print(f"      MISSING: {missing if missing else 'none'}")


def check_pptx(name, slides_idx):
    if not os.path.exists(path(name)):
        print(f"[PPTX] {name}: SKIP (not found)"); return
    prs = Presentation(path(name))
    ok, found = 0, set()
    for idx in slides_idx:
        slide = prs.slides[idx - 1]
        for el in slide._element.iter(pptx_qn("a:hlinkClick")):
            rid = el.get(pptx_qn("r:id"))
            rel = slide.part.rels[rid]
            if rel.is_external:
                found.add(rel.target_ref); ok += 1
    print(f"[PPTX] {name}: {ok} hyperlink runs on slides {slides_idx}")
    for u in sorted(found): print("      ->", u)
    report(name, found)


def check_pdf(name):
    if not os.path.exists(path(name)):
        print(f"[PDF ] {name}: SKIP (not found)"); return
    doc = fitz.open(path(name))
    links = [(pg.number + 1, l["uri"]) for pg in doc for l in pg.get_links() if l.get("uri")]
    print(f"[PDF ] {name}: {len(links)} URI links ({len(doc)} pages)")
    for pgn, u in links: print(f"      p{pgn} -> {u}")
    report(name, [u for _, u in links])
    doc.close()


def check_docx(name):
    if not os.path.exists(path(name)):
        print(f"[DOCX] {name}: SKIP (not found)"); return
    d = docx.Document(path(name))
    links = []
    for p in d.paragraphs:
        for h in p._p.findall(docx_qn("w:hyperlink")):
            rid = h.get(docx_qn("r:id"))
            if rid:
                rel = d.part.rels[rid]
                if rel.is_external:
                    links.append(rel.target_ref)
    print(f"[DOCX] {name}: {len(links)} hyperlink paragraphs")
    for u in links: print("      ->", u)
    report(name, links)


if __name__ == "__main__":
    print(f"OUT_DIR = {OUT}\n")
    check_pptx("Balainashok_Ain_2018_Pictorial_Guide_live-links.pptx", [2, 56])
    check_pptx("Balainashok_Ain_2018_Khuchra_Bikreta_Guide_live-links.pptx", [1, 47])
    check_pdf("nursery-guidelines-2008_slides_live-links.pdf")
    check_pdf("nursery-guidelines-2008_ebook_live-links.pdf")
    check_pdf("FRG-2024-Visual-Handbook_live-links.pdf")
    check_pdf("diagnostic-field-guide_handbook_live-links.pdf")
    check_docx("MoA_Rotation_Guide_IRAC_live-links.docx")
    print(f"\nSummary: {REPORT['checked']} document(s) checked, "
          f"{REPORT['missing']} with missing links.")
    sys.exit(1 if REPORT["missing"] else 0)
