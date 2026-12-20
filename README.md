# training-hub-v1 — SAAO Training Hub

Bengali-first, **zero-API-key, zero-dependency** training portal for SAAOs
(Sub-Assistant Agriculture Officers) and farmers — hosted free on
**GitHub Pages**.

**Live URL:** https://moniruzjaman.github.io/training-hub-v1/

By Abu Md. Moniruzzaman (Mithun), Deputy Director (Horticulture), DAE
Kurigram — December 2026.

## What this hub is

The hub does **discovery and sequencing, not re-implementation**: each module
card deep-links to an already-live app/PWA hosted on its own free tier
(GitHub Pages / Vercel custom domains). Nothing to log into, no API keys:

| # | Module | Live app |
|---|--------|----------|
| 01 | ফসলের স্বাস্থ্য ও রোগ নির্ণয় (Crop diagnosis) | https://cabi.krishiai.live/ |
| 02 | বালাইনাশক নিরাপদ ব্যবহার ও আইন (Pesticide law) | https://pesticide.krishiai.live/ |
| 03 | মাটির স্বাস্থ্য ও সার (FRG 2024) | https://moniruzjaman.github.io/fertilizer-handbook-2024/ |
| 04 | নার্সারি ব্যবস্থাপনা (Nursery 2008) | https://moniruzjaman.github.io/nursery-guidelines-2008/ |
| 05 | মিডিয়া ও রেফারেন্স লাইব্রেরি | https://pesticideact2018.vercel.app/ |
| 06 | কৃষকের স্বশিক্ষা | selected paths on the apps above |

## Why nothing can break the deployment

The deployed site is **one static HTML file** (`index.html`) plus a
`.nojekyll` marker. Concretely:

- **No build tools** — no npm, no Vite, no bundlers, no CI; GitHub Pages
  serves the files exactly as committed.
- **`.nojekyll`** — disables GitHub Pages' Jekyll processing entirely, so no
  Jekyll plugin/Markdown quirk can alter or fail the site.
- **No JavaScript, no fetch(), no external APIs** — the page is pure
  HTML+CSS with plain `<a href>` links. Zero API keys anywhere.
- **No CDN, no web fonts, no remote images** — system font stack only, so the
  site stays up even if every third-party service goes down; ideal on rural
  connections.
- The Python pipeline below is **build-time tooling only** — it never runs on
  GitHub Pages and is not needed for the site to serve.

## Python live-URL pipeline (PDF · DOCX · PPTX)

`scripts/embed_live_urls.py` processes training documents and inserts real
clickable live URLs **on the most relevant slides/pages**:

- **PPTX decks** → a "digital resources" link box on the index slide and the
  closing slide (6 live links each).
- **PDFs** → a dedicated clickable link page appended at the end.
- **DOCX** → inline live links after the Offline-Synchronization section plus
  a "Live references" block.

Every processed file links back to this hub's live URL
(`https://moniruzjaman.github.io/training-hub-v1/`), so a printed or shared
handout always leads trainees back to the live portal.

```bash
# run locally (not needed for the deployed site)
pip install python-pptx pymupdf python-docx
mkdir sources                     # put source PDF/DOCX/PPTX files here
python scripts/embed_live_urls.py # -> processed/
python scripts/verify_embedded.py # verify links truly embedded
```

The verified v1 output set (7 documents) is distributed separately as
`saao-training-hub-v1-documents.zip` for offline handouts.

## Deploying

Everything is already committed on `main`. To switch on GitHub Pages:

1. Repo **Settings → Pages → Build and deployment → Source: Deploy from a
   branch** → Branch: `main`, folder `/ (root)` → **Save**.
2. Live in ~1 minute at https://moniruzjaman.github.io/training-hub-v1/

CLI alternative:
`gh api -X POST repos/moniruzjaman/training-hub-v1/pages -f source[branch]=main -f source[path]=/`

Optional future custom domain: add `training.krishiai.live` as a CNAME in
Pages settings, then re-run the pipeline with
`HUB_LIVE=https://training.krishiai.live/`.

## Repo structure

```
training-hub-v1/
├── .nojekyll                  # disables Jekyll -> nothing can break Pages
├── index.html                 # the entire site (Bengali, mobile-first)
├── scripts/
│   ├── embed_live_urls.py     # PDF/DOCX/PPTX live-URL pipeline (0-key)
│   └── verify_embedded.py     # verifies embedded hyperlinks
└── README.md
```
