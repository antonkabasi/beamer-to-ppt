# beamer-to-ppt

Convert **Beamer-generated PDFs** to **PowerPoint (.pptx)** with a simple Makefile workflow.

- **Status:** _Under development_.
- **Rock‑solid today:** the trivial **full‑page image** mode (`as_image`) — each PDF page becomes one slide image.
- **Experimental:** TeX‑aware mode that tries to keep **figures/Ti*k*Z/math as images** and **plain text as editable text**. It works for some decks but can misplace/clip elements on complex slides. Prefer `as_image` when you need reliability.

---

## Why this exists

Copying Beamer slides into Google Slides / PowerPoint by hand is painful. This repo aims to automate conversion with zero GUI steps and predictable output.

- **Stable path:** `make as_image` → importable PPTX with near‑perfect visual fidelity.
- **Ambitious path:** `make texaware` → separates text vs. graphics/math (expect rough edges).

---

## Requirements

### System
- Linux/macOS recommended
- `poppler-utils` (backend for `pdf2image`)

### Python (3.9+)

The Python stack is MIT‑licensed:
- `python-pptx`
- `pdfminer.six`
- `pdf2image`
- `pillow`
- `numpy`

Install into a virtualenv via `make deps`.

---

## Quick start

```bash
# 1) Set up Python venv + deps
make deps

# 2) Put your PDFs in ./assets (or ./in)
#    e.g., assets/MyDeck.pdf

# 3) Stable conversion (one image per page)
make as_image

# Output appears in ./out, e.g. out/MyDeck.pptx
```

---

## Project layout

```
.
├─ assets/         # input PDFs you want to convert
├─ in/             # alternate input dir (optional)
├─ out/            # generated PPTX files
├─ scripts/
│  └─ beamer_pdf_to_pptx.py   # converter (MODE=auto|as_image)
├─ Makefile
├─ requirements.txt
└─ README.md
```

---

## Make targets

- `make sysdeps` – sanity‑check for `poppler-utils`, detect `mutool` if present.
- `make deps` – create `.venv` and install Python requirements.
- `make examples` – **alias of `as_image`** (stable default): convert `assets/*.pdf` → `out/*.pptx`.
- `make as_image` – stable baseline (each PDF page becomes one slide image).
- `make texaware` – experimental TeX‑aware mode: figures/Ti*k*Z/math as **images**, plain text as **editable text** (no background layer).
- `make in` – convert `in/*.pdf` (stable baseline by default).
- `make one FILE=path/to/file.pdf [MODE=as_image|auto] [DPI=300]` – convert a single file.
- `make svg_pages` – export each PDF page to **SVG** (great for manual cleanup/copy in Inkscape).
- `make clean` – remove temporary images.
- `make distclean` – remove virtualenv and output files.

### Modes

- `MODE=as_image` → **recommended** for production use; visually faithful; easy to import to Google Slides.
- `MODE=auto` → attempts **TeX‑aware** if a same‑named `.tex` sits next to the PDF; otherwise falls back to `as_image` automatically.

---

## Configuration

- `DPI` (default `300`) controls raster clarity for images and crops:
```bash
make as_image DPI=200            # smaller files, lower resolution
make one FILE=assets/MyDeck.pdf MODE=auto DPI=400
```

---

## Known limitations

- **TeX‑aware mode is experimental**:
  - Complex Ti*k*Z, overlapping layers, gradients, or intricate math blocks can be **misdetected** or **clipped**.
  - Beamer frametitle bars / decorative backgrounds might be partially separated or missed.
  - If fidelity matters, prefer `as_image` or `svg_pages` + manual edits.

- **Fonts:** Embedded/subset fonts with unusual encodings can break text extraction; such lines are skipped (visual fidelity is preserved in `as_image`, or can be manually edited via `svg_pages`).

---

## Tips

- For editing inside Slides/PowerPoint:
  - Use `make as_image` to get a faithful base you can annotate.
  - Or use `make svg_pages`, open the produced SVG pages in **Inkscape**, then copy/paste cleaned elements into Slides.

- Keep a **`.tex` file next to the `.pdf`** (same basename) to improve TeX‑aware detection when using `MODE=auto`.

---

## Roadmap

- Better math/graphic segmentation directly from PDF operators.
- Improved Ti*k*Z grouping heuristics.
- Optional font mapping to preserve text color/families more reliably.
- Configurable toggles (e.g., keep frametitle as text).

---

## License

All code in this repo is intended to be **MIT‑licensed** (compatible with the Python stack used here). Add a `LICENSE` file before distributing.