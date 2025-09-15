#!/usr/bin/env python3
# MIT-only stack: pdfminer.six + pdf2image + Pillow + numpy + python-pptx
# Default (auto): TeX-aware if same-named .tex exists; otherwise fall back to full-page images.
# TeX-aware mode:
#   - NO full-page background image
#   - Figures/TikZ + ALL math as separate overlay images (with generous, asymmetric padding)
#   - Plain text as per-line editable text (zero margins, top-anchored)

import argparse
import re
import sys
from pathlib import Path
from statistics import median
from typing import List, Tuple, Set

import numpy as np
from PIL import Image
from pdf2image import convert_from_path
from pdfminer.high_level import extract_pages
from pdfminer.layout import LAParams, LTTextBoxHorizontal, LTTextLine, LTChar, LTFigure

from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

EMU_PER_INCH = 914400
PT_PER_INCH  = 72.0

# -------- Tunables --------
DPI_DEFAULT     = 300
# Asymmetric padding for image crops (pt) to avoid clipping summation tails, arrowheads, etc.
PAD_L_PT        = 2.0
PAD_R_PT        = 3.0
PAD_T_PT        = 2.0
PAD_B_PT        = 3.5
# Extra pixel pad after pt→px rounding
PAD_PX          = 2
# Text boxes: per-line, no wrapping
LINE_TEXT_WRAP  = False

def emu_in(inches: float) -> Emu:
    return Emu(inches * EMU_PER_INCH)

# -------- TeX parsing (lightweight; just to improve math detection) --------
MATH_ENV_NAMES = (
    "equation","equation*","align","align*","gather","gather*",
    "multline","multline*","displaymath","eqnarray","eqnarray*"
)

def _split_math_tokens(s: str) -> List[str]:
    return [w for w in re.findall(r"\\[A-Za-z]+|[A-Za-z]+|[0-9]+|[^\sA-Za-z0-9]", s) if w.strip()]

def load_tex_math_tokens(tex_path: Path) -> Set[str]:
    s = tex_path.read_text(encoding="utf-8", errors="ignore")
    tokens: Set[str] = set()
    for m in re.finditer(r"\$(.+?)\$", s, flags=re.S):             tokens.update(_split_math_tokens(m.group(1)))
    for m in re.finditer(r"\\\((.+?)\\\)", s, flags=re.S):         tokens.update(_split_math_tokens(m.group(1)))
    for m in re.finditer(r"\\\[(.+?)\\\]", s, flags=re.S):         tokens.update(_split_math_tokens(m.group(1)))
    for m in re.finditer(r"\$\$(.+?)\$\$", s, flags=re.S):         tokens.update(_split_math_tokens(m.group(1)))
    for env in MATH_ENV_NAMES:
        for m in re.finditer(rf"\\begin\{{{env}\}}(.+?)\\end\{{{env}\}}", s, flags=re.S):
            tokens.update(_split_math_tokens(m.group(1)))
    for m in re.finditer(r"\\(vec|hat|bar|overrightarrow|overline|frac|sqrt|sum|int|lim|sin|cos|tan|theta|phi|alpha|beta|gamma)\b", s):
        tokens.add("\\" + m.group(1))
    tokens.update(list("=±×·∙⋅→←↔⇒⇔≤≥∞∑∫√∂∇"))
    return {t for t in tokens if t}

# -------- PDF layout helpers --------
def collect_blocks(pdf_path: Path, laparams: LAParams):
    pages = []
    for layout in extract_pages(str(pdf_path), laparams=laparams):
        figs, texts = [], []
        for obj in layout:
            if isinstance(obj, LTFigure):
                figs.append(("figure", obj.bbox, obj))
            elif isinstance(obj, LTTextBoxHorizontal):
                texts.append(("text", obj.bbox, obj))
        pages.append((figs, texts))
    return pages

def extract_text_lines(box: LTTextBoxHorizontal) -> List[Tuple[LTTextLine, str]]:
    out: List[Tuple[LTTextLine, str]] = []
    for line in box:
        if isinstance(line, LTTextLine):
            out.append((line, line.get_text().rstrip("\n")))
    return out

def median_font_size(obj) -> float:
    sizes: List[float] = []
    for line in (obj if isinstance(obj, LTTextBoxHorizontal) else [obj]):
        if isinstance(line, LTTextLine):
            for ch in line:
                if isinstance(ch, LTChar):
                    sizes.append(ch.size)
    return median(sizes) if sizes else 14.0

# -------- Classifiers (math vs text) --------
MATH_FONT_HINTS = tuple(x.lower() for x in [
    "cmr","cmmi","cmsy","cmex","latin modern math","lmroman","lmmath",
    "stix","xits","tex","newtxmath","newpxmath","asmmath","euler","mtmi","symbol"
])
CID_RE = re.compile(r"\(cid:\s*\d+\)", re.I)

def _strip_subset(name: str) -> str:
    return (name or "").split("+", 1)[-1].lower()

def fonts_ratio_and_sizes(box: LTTextBoxHorizontal) -> Tuple[float,int]:
    fonts, sizes = [], []
    for line in box:
        if isinstance(line, LTTextLine):
            for ch in line:
                if isinstance(ch, LTChar):
                    fonts.append(_strip_subset(getattr(ch, "fontname", "")))
                    sizes.append(getattr(ch, "size", 0.0))
    if not fonts:
        return 0.0, 0
    math_hits = sum(any(h in f for h in MATH_FONT_HINTS) for f in fonts)
    distinct_sizes = len({round(s*2)/2.0 for s in sizes if s > 0})
    return math_hits/max(1,len(fonts)), distinct_sizes

def is_clean_text(txt: str) -> bool:
    if not txt: return False
    if CID_RE.search(txt): return False
    printable = sum(ch.isprintable() and ch != "\uFFFD" for ch in txt)
    return printable / max(1,len(txt)) >= 0.85

def is_math_line(txt: str, hint: Set[str]) -> bool:
    if not txt: return False
    if any(tok in txt for tok in ("=", "≤", "≥", "∞", "→", "←", "∑", "∫", "√")): return True
    if hint and any(t in txt for t in hint): return True
    sym_ratio = sum(1 for c in txt if not (c.isalnum() or c.isspace())) / max(1, len(txt))
    return sym_ratio > 0.35

def is_math_box(box: LTTextBoxHorizontal, txt: str, hint: Set[str]) -> bool:
    if is_math_line(txt, hint): return True
    ratio, n_sizes = fonts_ratio_and_sizes(box)
    return (ratio >= 0.20) or (n_sizes >= 3)

# -------- Text color vs background (for readability) --------
def pick_text_color_from_bg(img: Image.Image, left_px: int, top_px: int, right_px: int, bottom_px: int) -> RGBColor:
    crop = img.convert("RGB").crop((left_px, top_px, right_px, bottom_px))
    if crop.size[0] <= 0 or crop.size[1] <= 0:
        return RGBColor(0,0,0)
    arr = np.asarray(crop).astype(np.float32) / 255.0
    luma = (0.2126*arr[:,:,0] + 0.7152*arr[:,:,1] + 0.0722*arr[:,:,2]).mean()
    return RGBColor(255,255,255) if luma < 0.5 else RGBColor(0,0,0)

# -------- TeX-aware builder (no background layer) --------
def build_tex_aware(pdf_path: Path, out_pptx: Path, dpi: int, tex_path: Path):
    try:
        pages = convert_from_path(str(pdf_path), dpi=dpi)
    except Exception as e:
        raise SystemExit(f"pdf2image/poppler error: {e}\nHint: sudo apt install poppler-utils")
    if not pages:
        raise SystemExit("No pages rendered. Is the PDF valid?")

    laparams = LAParams(char_margin=2.0, line_margin=0.4, word_margin=0.1, all_texts=True)
    pages_blocks = collect_blocks(pdf_path, laparams)
    math_hint: Set[str] = set()
    try:
        if tex_path and tex_path.exists():
            math_hint = load_tex_math_tokens(tex_path)
    except Exception:
        math_hint = set()

    scale = dpi / PT_PER_INCH  # px per pt
    w_px, h_px = pages[0].size
    pw_pt = w_px / scale
    ph_pt = h_px / scale
    slide_w_in = pw_pt / PT_PER_INCH
    slide_h_in = ph_pt / PT_PER_INCH

    prs = Presentation()
    prs.slide_width  = emu_in(slide_w_in)
    prs.slide_height = emu_in(slide_h_in)

    tmpdir = Path("tmp_beamer_imgs")
    tmpdir.mkdir(parents=True, exist_ok=True)

    for pno, (base_img, (figs, texts)) in enumerate(zip(pages, pages_blocks), start=1):
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        def add_overlay_image(tag: str, x0, y0, x1, y1):
            # Asymmetric padding in points -> pixels
            x0e = x0 - PAD_L_PT
            y0e = y0 - PAD_B_PT
            x1e = x1 + PAD_R_PT
            y1e = y1 + PAD_T_PT
            left_px   = max(0,  int(x0e * scale) - PAD_PX)
            top_px    = max(0,  int((ph_pt - y1e) * scale) - PAD_PX)
            right_px  = min(base_img.width,  int(np.ceil(x1e * scale)) + PAD_PX)
            bottom_px = min(base_img.height, int(np.ceil((ph_pt - y0e) * scale)) + PAD_PX)
            if right_px <= left_px or bottom_px <= top_px:
                return
            crop = base_img.crop((left_px, top_px, right_px, bottom_px))
            out = tmpdir / f"p{pno:03d}_{tag}_{left_px}_{top_px}.png"
            crop.save(out)
            # Position in inches (from pixels)
            left_in   = left_px   / float(dpi)
            top_in    = top_px    / float(dpi)
            width_in  = (right_px - left_px)  / float(dpi)
            height_in = (bottom_px - top_px)  / float(dpi)
            slide.shapes.add_picture(
                str(out),
                emu_in(left_in),          # <-- fixed: use emu_in for positions
                emu_in(top_in),           # <-- fixed: use emu_in for positions
                width=emu_in(width_in),
                height=emu_in(height_in)
            )

        # 1) Figures first (TikZ panels, images, vector art)
        for _, (x0, y0, x1, y1), _ in figs:
            add_overlay_image("fig", x0, y0, x1, y1)

        # 2) Math text boxes as images
        for _, (x0, y0, x1, y1), box in texts:
            txt_box = "\n".join(s for _, s in extract_text_lines(box))
            if is_math_box(box, txt_box, math_hint):
                add_overlay_image("math", x0, y0, x1, y1)

        # 3) Clean plain text per line as editable text (no background layer)
        for _, (_, _, _, _), box in texts:
            lines = extract_text_lines(box)
            txt_box = "\n".join(s for _, s in lines)
            if is_math_box(box, txt_box, math_hint):
                continue
            for line, text in lines:
                if not is_clean_text(text):
                    continue
                lx0, ly0, lx1, ly1 = line.bbox
                left_in   = lx0 / PT_PER_INCH
                top_in    = (ph_pt - ly1) / PT_PER_INCH
                width_in  = (lx1 - lx0) / PT_PER_INCH
                height_in = (ly1 - ly0) / PT_PER_INCH

                tb = slide.shapes.add_textbox(
                    emu_in(left_in), emu_in(top_in),
                    emu_in(width_in), emu_in(height_in)
                )
                tf = tb.text_frame
                tf.clear()
                tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                tf.vertical_anchor = MSO_ANCHOR.TOP
                tf.word_wrap = LINE_TEXT_WRAP
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT
                r = p.add_run()
                r.text = text
                r.font.size = Pt(median_font_size(line))

                # choose black/white for contrast using base image under the line
                lpx = int(lx0 * scale)
                tpx = int((ph_pt - ly1) * scale)
                rpx = int(np.ceil(lx1 * scale))
                bpx = int(np.ceil((ph_pt - ly0) * scale))
                r.font.color.rgb = pick_text_color_from_bg(base_img, lpx, tpx, rpx, bpx)

    prs.save(str(out_pptx))
    print(f"Done (TeX-aware, no background): {out_pptx}")

# -------- Full-page fallback --------
def build_fullpage(pdf_path: Path, out_pptx: Path, dpi: int):
    try:
        pages = convert_from_path(str(pdf_path), dpi=dpi)
    except Exception as e:
        raise SystemExit(f"pdf2image/poppler error: {e}\nHint: sudo apt install poppler-utils")
    if not pages:
        raise SystemExit("No pages rendered. Is the PDF valid?")
    w_px, h_px = pages[0].size
    slide_w_in = w_px / float(dpi)
    slide_h_in = h_px / float(dpi)
    prs = Presentation()
    prs.slide_width  = emu_in(slide_w_in)
    prs.slide_height = emu_in(slide_h_in)
    tmpdir = Path("tmp_beamer_imgs"); tmpdir.mkdir(parents=True, exist_ok=True)
    for i, img in enumerate(pages, start=1):
        p = tmpdir / f"page_{i:03d}.png"
        img.save(p, "PNG")
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_picture(str(p), Emu(0), Emu(0),
                                 width=emu_in(slide_w_in), height=emu_in(slide_h_in))
    prs.save(str(out_pptx))
    print(f"Done (full-page images): {out_pptx}")

# -------- CLI --------
def main():
    ap = argparse.ArgumentParser(
        description="Beamer PDF → PPTX. Default: TeX-aware (figures/TikZ & math as images; text as editable). "
                    "If no same-named .tex, falls back to full-page images. No background in TeX-aware mode."
    )
    ap.add_argument("pdf", type=Path, help="Input PDF")
    ap.add_argument("--output", type=Path, required=True, help="Output PPTX path")
    ap.add_argument("--dpi", type=int, default=DPI_DEFAULT, help="Rendering DPI (default 300)")
    # Back-compat flag if your Makefile still passes it:
    ap.add_argument("--raster-dpi", type=int, help=argparse.SUPPRESS)
    ap.add_argument("--mode", choices=["auto","as_image"], default="auto",
                    help="auto (default, TeX-aware if .tex exists), or as_image (flat full-page images)")
    args = ap.parse_args()

    dpi = args.dpi if args.raster_dpi is None else args.raster_dpi
    pdf_path: Path = args.pdf
    if not pdf_path.exists():
        raise SystemExit(f"PDF not found: {pdf_path}")

    if args.mode == "as_image":
        build_fullpage(pdf_path, args.output, dpi=int(dpi))
        return

    tex_path = pdf_path.with_suffix(".tex")
    if tex_path.exists():
        build_tex_aware(pdf_path, args.output, dpi=int(dpi), tex_path=tex_path)
    else:
        print(f"[warn] No TeX file next to '{pdf_path.name}'. Falling back to full-page images.", file=sys.stderr)
        build_fullpage(pdf_path, args.output, dpi=int(dpi))

if __name__ == "__main__":
    main()
