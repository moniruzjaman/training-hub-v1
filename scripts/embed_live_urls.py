#!/usr/bin/env python3
"""
SAAO Training Hub v1 — live-URL embedding pipeline (zero-API-key).

Processes PDF / DOCX / PPTX training documents and inserts real, clickable
live URLs on the MOST RELEVANT slides/pages:

  PPTX decks : index slide (slide 2) + closing slide (last slide)
               -> a "digital resources" textbox with 6 live links
  PDFs       : appends a dedicated link page (clickable annotations) at the end
  DOCX       : inline links after the "Offline Synchronization" section
               + a "Live references" block at the end

Everything is static — no API keys, no network calls, no logins.
The URLs embedded point to already-deployed live module apps.

Usage (from the repo root):
    pip install python-pptx pymupdf python-docx
    mkdir sources && cp /path/to/source/documents/* sources/
    python scripts/embed_live_urls.py            # -> processed/
    python scripts/verify_embedded.py            # verify links really embedded

Configuration (env vars):
    HUB_LIVE   live URL of this hub (default: the GitHub Pages URL below)
    SRC_DIR    source documents folder   (default: sources/)
    OUT_DIR    output folder             (default: processed/)
"""
import os
import sys

from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import fitz  # PyMuPDF
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

HUB_LIVE = os.environ.get(
    "HUB_LIVE", "https://moniruzjaman.github.io/training-hub-v1/")
SRC_DIR = os.environ.get("SRC_DIR", os.path.join(REPO, "sources"))
OUT_DIR = os.environ.get("OUT_DIR", os.path.join(REPO, "processed"))
os.makedirs(OUT_DIR, exist_ok=True)

# The six live resources embedded into every processed document.
LINKS = [
    ("বালাইনাশক আইন ২০১৮ — PesticideNext পোর্টাল", "https://pesticide.krishiai.live/",
     "PesticideNext Portal (pesticide.krishiai.live)"),
    ("ডেক ডাউনলোড — পিক্টোরিয়াল গাইড PPTX",
     "https://pesticideact2018.vercel.app/decks/Balainashok_Ain_2018_Pictorial_Guide.pptx",
     "Deck download — Pictorial Guide PPTX"),
    ("ফসল রোগ নির্ণয় — CABI ডায়াগনোসিস অ্যাপ", "https://cabi.krishiai.live/",
     "Crop diagnosis — CABI app (cabi.krishiai.live)"),
    ("মাটি ও সার — FRG 2024 হ্যান্ডবুক PWA", "https://moniruzjaman.github.io/fertilizer-handbook-2024/",
     "Soil & fertilizer — FRG 2024 PWA"),
    ("নার্সারি নির্দেশিকা ২০০৮ — গেজেট ইবুক", "https://moniruzjaman.github.io/nursery-guidelines-2008/",
     "Nursery Guidelines 2008 — gazette ebook"),
    ("SAAO প্রশিক্ষণ হাব (এই পোর্টাল)", HUB_LIVE,
     "SAAO Training Hub — this portal"),
]

# ----------------------------------------------------------------------------
# PPTX helpers
# ----------------------------------------------------------------------------

def add_hyperlink(run, url):
    """python-pptx: build the hyperlink relationship on the run's slide part."""
    part = run.part
    rId = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    rPr = run._r.get_or_add_rPr()
    for el in rPr.findall(qn("a:hlinkClick")):
        rPr.remove(el)
    hlink = OxmlElement("a:hlinkClick")
    hlink.set(qn("r:id"), rId)
    rPr.append(hlink)
    return rId


def add_textbox_with_links(slide, left, top, width, height, lines,
                           font_name="Noto Sans Bengali", font_pt=12,
                           color=(16, 85, 140), bold=False):
    """lines: list of (label, url, roman) -> one textbox, each line a clickable link."""
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    first = True
    for label, url, roman in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = "🔗 " + label
        f = run.font
        f.name = font_name
        f.size = Pt(font_pt)
        f.bold = bold
        f.color.rgb = RGBColor(*color)
        try:
            add_hyperlink(run, url)
        except Exception as e:
            print("   hlink fail:", e)
    return tb


def add_label_textbox(slide, left, top, width, height, text,
                      font_name="Noto Sans Bengali", font_pt=12,
                      color=(60, 60, 67), bold=True):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    f = run.font
    f.name = font_name
    f.size = Pt(font_pt)
    f.bold = bold
    f.color.rgb = RGBColor(*color)
    return tb


def process_pptx(src_path, out_name, index_slide_no=2, bengali_font=True):
    """Insert live links on the index slide and the closing (last) slide."""
    prs = Presentation(src_path)
    n = len(prs.slides)  # total slides
    W, H = prs.slide_width, prs.slide_height
    targets = sorted(set([index_slide_no, n]))  # index + closing slide
    font = "Noto Sans Bengali" if bengali_font else "Arial"

    for idx in targets:
        slide = prs.slides[idx - 1]
        add_label_textbox(
            slide, Emu(640080), Emu(365760), Emu(10972800), Emu(365760),
            "ডিজিটাল রিসোর্স — সরাসরি ক্লিক করুন (live URL):",
            font_name=font, font_pt=12 if bengali_font else 11)
        add_textbox_with_links(
            slide, Emu(640080), Emu(731520), Emu(10972800), Emu(3200400),
            LINKS, font_name=font, font_pt=12 if bengali_font else 9)
        print(f"  slide {idx}/{n}: {len(LINKS)} live links inserted")

    out = os.path.join(OUT_DIR, out_name)
    prs.save(out)
    print("  saved:", out)
    return out


# ----------------------------------------------------------------------------
# PDFs: append a live-links page (with clickable annotations)
# ----------------------------------------------------------------------------

def append_link_page(src_path, out_name):
    doc = fitz.open(src_path)
    ref = doc[-1].rect
    W, H = ref.width, ref.height
    pg = doc.new_page(width=W, height=H)

    FS = "/usr/share/fonts/truetype/freefont/FreeSerif.ttf"  # Bengali glyphs

    pg.draw_rect(fitz.Rect(24, 24, W - 24, H - 24),
                 color=(0.85, 0.92, 0.98), fill=(0.97, 0.98, 1.0), width=1.2)
    pg.insert_text(fitz.Point(W / 2 - 200, 70), "SAAO প্রশিক্ষণ হাব — ডিজিটাল রিসোর্স",
                   fontfile=FS, fontname="F0", fontsize=16, color=(0.05, 0.25, 0.45))
    pg.insert_text(fitz.Point(W / 2 - 150, 95), "লাইভ লিংক — সরাসরি ক্লিক করুন (click to open)",
                   fontfile=FS, fontname="F0", fontsize=11, color=(0.3, 0.35, 0.4))

    y = 135
    row_h = max(46, (H - 190) // (len(LINKS) + 1))
    for label, url, roman in LINKS:
        pg.draw_rect(fitz.Rect(48, y - 18, W - 48, y + 18),
                     fill=(0.94, 0.97, 1.0), color=(0.6, 0.75, 0.9), width=0.8)
        pg.insert_text(fitz.Point(60, y - 2), label,
                       fontfile=FS, fontname="F0", fontsize=10.5,
                       color=(0.05, 0.25, 0.45))
        pg.insert_text(fitz.Point(60, y + 11), roman + "  ·  " + url,
                        fontname="helv", fontsize=9, color=(0.10, 0.40, 0.70))
        pg.insert_link({"kind": fitz.LINK_URI,
                        "from": fitz.Rect(48, y - 18, W - 48, y + 18),
                        "uri": url})
        y += row_h
    pg.insert_text(fitz.Point(48, H - 40),
                   "SAAO Training Hub v1 · zero-API-key · static delivery · Dec 2026",
                   fontname="helv", fontsize=8.5, color=(0.45, 0.45, 0.5))

    out = os.path.join(OUT_DIR, out_name)
    doc.save(out, garbage=3, deflate=True)
    doc.close()
    print(f"  {out_name}: link page appended ({len(LINKS)} links)")
    return out


# ----------------------------------------------------------------------------
# DOCX: inline links + references block
# ----------------------------------------------------------------------------

def process_docx(src_path, out_name):
    d = docx.Document(src_path)

    def add_hyperlink_para(paragraph, label, url):
        part = paragraph.part
        r_id = part.relate_to(
            url,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
            is_external=True)
        hyperlink = OxmlElement("w:hyperlink")
        hyperlink.set(qn("r:id"), r_id)
        new_run = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        color = OxmlElement("w:color"); color.set(qn("w:val"), "10559E"); rPr.append(color)
        u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rPr.append(u)
        new_run.append(rPr)
        t = OxmlElement("w:t"); t.text = label
        new_run.append(t)
        hyperlink.append(new_run)
        paragraph._p.append(hyperlink)

    # insert live links after the "Offline Synchronization" paragraph (§4.3)
    target = None
    for p in d.paragraphs:
        if "Offline Synchronization" in p.text:
            target = p
            break
    if target is not None:
        anchor = d.add_paragraph("")
        target._p.addnext(anchor._p)
        anchor.paragraph_format.space_before = docx.shared.Pt(4)
        run = anchor.add_run("Live tools: ")
        run.bold = True
        add_hyperlink_para(anchor, "PesticideNext portal (pesticide.krishiai.live)",
                           "https://pesticide.krishiai.live/")
        anchor.add_run(" · ")
        add_hyperlink_para(anchor, "IRAC rotation guide PDF",
                           "https://pesticide.krishiai.live/downloads/MoA_Rotation_Guide_IRAC.pdf")
        anchor.add_run(" · ")
        add_hyperlink_para(anchor, "SAAO Training Hub", HUB_LIVE)
        print("  DOCX: inline live links added under Offline Synchronization")

    d.add_paragraph("")
    h = d.add_paragraph("Live references (SAAO Training Hub)")
    h.style = d.styles["Heading 5"]
    for label, url, roman in LINKS:
        p = d.add_paragraph()
        run = p.add_run("• " + label + " (" + roman + ") — ")
        add_hyperlink_para(p, url, url)
    out = os.path.join(OUT_DIR, out_name)
    d.save(out)
    print("  saved:", out)
    return out


# ----------------------------------------------------------------------------

def src(name):
    path = os.path.join(SRC_DIR, name)
    if not os.path.exists(path):
        print(f"  SKIP (not found): {path}")
        return None
    return path


if __name__ == "__main__":
    print(f"HUB_LIVE = {HUB_LIVE}")
    print(f"SRC_DIR  = {SRC_DIR}")
    print(f"OUT_DIR  = {OUT_DIR}\n")

    jobs = [
        ("pptx-bengali", lambda: process_pptx(
            src("Balainashok_Ain_2018_Pictorial_Guide.pptx"),
            "Balainashok_Ain_2018_Pictorial_Guide_live-links.pptx",
            index_slide_no=2, bengali_font=True)),
        ("pptx-roman", lambda: process_pptx(
            src("Balainashok_Ain_2018_Khuchra_Bikreta_Guide.pptx"),
            "Balainashok_Ain_2018_Khuchra_Bikreta_Guide_live-links.pptx",
            index_slide_no=1, bengali_font=False)),
        ("pdf", lambda: [
            append_link_page(src(p), o) for p, o in [
                ("nursery-guidelines-2008_slides.pdf",
                 "nursery-guidelines-2008_slides_live-links.pdf"),
                ("nursery-guidelines-2008_ebook.pdf",
                 "nursery-guidelines-2008_ebook_live-links.pdf"),
                ("FRG-2024-Visual-Handbook.pdf",
                 "FRG-2024-Visual-Handbook_live-links.pdf"),
                ("diagnostic-field-guide_handbook.pdf",
                 "diagnostic-field-guide_handbook_live-links.pdf"),
            ] if src(p) is not None]),
        ("docx", lambda: process_docx(
            src("MoA_Rotation_Guide_IRAC.docx"),
            "MoA_Rotation_Guide_IRAC_live-links.docx")),
    ]

    ran = 0
    for label, fn in jobs:
        print(f"== {label} ==")
        try:
            fn(); ran += 1
        except Exception as e:
            print("  ERROR:", e)

    if ran == 0:
        sys.exit("No source documents found — place PDF/DOCX/PPTX files in "
                 f"{SRC_DIR} and re-run.")
    print(f"\nDONE. Outputs in {OUT_DIR}")
