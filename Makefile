SHELL := /bin/bash

# ---- Paths ----
VENV        := .venv
PY          := $(VENV)/bin/python
PIP         := $(VENV)/bin/pip

ASSETS_DIR  := assets
IN_DIR      := in
OUT_DIR     := out
SCRIPTS_DIR := scripts
SCRIPT      := $(SCRIPTS_DIR)/beamer_pdf_to_pptx.py

# ---- Options ----
DPI ?= 300   # rendering DPI; higher = larger, crisper images

# ---- Phonies ----
.PHONY: help sysdeps deps examples texaware as_image svg_pages in one pptx clean distclean

help:
	@echo "Targets:"
	@echo "  make sysdeps     # check for poppler-utils (and mutool if present)"
	@echo "  make deps        # create venv and install Python deps"
	@echo "  make examples    # convert assets/*.pdf as FULL-PAGE IMAGES (stable baseline)"
	@echo "  make texaware    # TeX-aware conversion (figures/math as images; text as text)"
	@echo "  make as_image    # alias of examples (full-page images)"
	@echo "  make svg_pages   # export each PDF page to SVG via mutool/inkscape for manual editing"
	@echo "  make in          # convert in/*.pdf (full-page images)"
	@echo "  make one FILE=path/to/file.pdf [MODE=as_image|auto] [DPI=300]"
	@echo "  make clean / distclean"

# ---- System dependency sanity check ----
sysdeps:
	@if ! command -v pdftoppm >/dev/null 2>&1; then \
	  echo "Missing 'poppler-utils' (pdftoppm). Install it, e.g.:"; \
	  echo "  sudo apt install poppler-utils"; \
	  exit 1; \
	else echo "Found poppler-utils."; fi
	@command -v mutool >/dev/null 2>&1 && echo "Found mutool (mupdf-tools)." || echo "mutool not found (optional)."

# ---- Python deps / venv ----
deps: $(VENV)/.deps.stamp

$(VENV)/.deps.stamp: requirements.txt | $(VENV)
	@. $(VENV)/bin/activate; \
	$(PIP) install --upgrade pip wheel; \
	$(PIP) install -r requirements.txt
	@touch $@

$(VENV):
	python -m venv $(VENV)

# ========================= Conversion targets =========================

# Default now uses the STABLE baseline (full-page images), since TeX-aware can be brittle.
examples: as_image

# TeX-aware attempt (uses same-named .tex if present; NO background layer).
texaware: deps
	@mkdir -p $(OUT_DIR); \
	found=0; \
	for f in $(ASSETS_DIR)/*.pdf; do \
	  [ -e "$$f" ] || continue; found=1; \
	  name=$$(basename "$$f" .pdf); \
	  echo ">> TeX-aware: $$f -> $(OUT_DIR)/$${name}.pptx"; \
	  $(PY) $(SCRIPT) "$$f" --output "$(OUT_DIR)/$${name}.pptx" --dpi $(DPI) --mode auto; \
	done; \
	if [ $$found -eq 0 ]; then echo "No PDFs found in $(ASSETS_DIR)/"; fi; \
	echo "Done."

# Always-good baseline: one full-bleed image per page
as_image: deps
	@mkdir -p $(OUT_DIR); \
	found=0; \
	for f in $(ASSETS_DIR)/*.pdf; do \
	  [ -e "$$f" ] || continue; found=1; \
	  name=$$(basename "$$f" .pdf); \
	  echo ">> Full-page images: $$f -> $(OUT_DIR)/$${name}.pptx"; \
	  $(PY) $(SCRIPT) "$$f" --output "$(OUT_DIR)/$${name}.pptx" --dpi $(DPI) --mode as_image; \
	done; \
	if [ $$found -eq 0 ]; then echo "No PDFs found in $(ASSETS_DIR)/"; fi; \
	echo "Done."

# Export each PDF page to SVG for manual tweaking in Inkscape (best fidelity for copy/paste)
svg_pages: sysdeps
	@mkdir -p $(OUT_DIR)/svg; \
	found=0; \
	for f in $(ASSETS_DIR)/*.pdf; do \
	  [ -e "$$f" ] || continue; found=1; \
	  name=$$(basename "$$f" .pdf); \
	  echo ">> Exporting SVG pages for $$f -> $(OUT_DIR)/svg/$${name}_%03d.svg"; \
	  if command -v mutool >/dev/null 2>&1; then \
	    mutool draw -F svg -o "$(OUT_DIR)/svg/$${name}_%03d.svg" "$$f"; \
	  else \
	    pages=$$(pdfinfo "$$f" | awk '/^Pages:/ {print $$2}'); \
	    i=1; \
	    while [ $$i -le $$pages ]; do \
	      printf -v p "%03d" $$i; \
	      inkscape --pdf-poppler --pdf-page=$$i --export-type=svg \
	        --export-filename="$(OUT_DIR)/svg/$${name}_$${p}.svg" "$$f"; \
	      i=$$((i+1)); \
	    done; \
	  fi; \
	done; \
	if [ $$found -eq 0 ]; then echo "No PDFs found in $(ASSETS_DIR)/"; fi; \
	echo "SVG export done (open with: inkscape $(OUT_DIR)/svg/*.svg)"

# Convert PDFs in ./in/ using stable baseline
in: deps
	@mkdir -p $(OUT_DIR); \
	found=0; \
	for f in $(IN_DIR)/*.pdf; do \
	  [ -e "$$f" ] || continue; found=1; \
	  name=$$(basename "$$f" .pdf); \
	  echo ">> Full-page images: $$f -> $(OUT_DIR)/$${name}.pptx"; \
	  $(PY) $(SCRIPT) "$$f" --output "$(OUT_DIR)/$${name}.pptx" --dpi $(DPI) --mode as_image; \
	done; \
	if [ $$found -eq 0 ]; then echo "No PDFs found in $(IN_DIR)/"; fi; \
	echo "Done."

# Convert a single file (MODE=as_image|auto; default as_image for reliability)
one: deps
ifndef FILE
	$(error Usage: make one FILE=path/to/file.pdf [DPI=300] [MODE=as_image|auto])
endif
	@mkdir -p $(OUT_DIR)
	@name=$$(basename "$(FILE)" .pdf); \
	mode=$${MODE:-as_image}; \
	echo ">> $(FILE) -> $(OUT_DIR)/$$name.pptx ($$mode)"; \
	$(PY) $(SCRIPT) "$(FILE)" --output "$(OUT_DIR)/$$name.pptx" --dpi $(DPI) --mode $$mode

# alias to process ./in
pptx: in

# ---- Cleanup ----
clean:
	@rm -rf tmp_beamer_imgs

distclean: clean
	@rm -rf $(VENV) $(OUT_DIR)/*
