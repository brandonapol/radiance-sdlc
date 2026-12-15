# Agentic SDLC: Same lifecycle, different focus

Interactive HTML slide deck and translated PowerPoint (`.pptx`) presentation comparing a traditional software development lifecycle with an AI-assisted, spec-driven flow.

## Live Presentation

- **Web Deck (GitHub Pages):** https://brandonapol.github.io/radiance-sdlc/
- **PowerPoint Deck (`.pptx`):** [`agentic-sdlc-deck.pptx`](./agentic-sdlc-deck.pptx) (also served at `https://brandonapol.github.io/radiance-sdlc/agentic-sdlc-deck.pptx`)

## Contents

- `index.html` / `agentic-sdlc-deck.html` — Interactive 31-slide web presentation (arrow keys to navigate, `N` to toggle speaker notes).
- `agentic-sdlc-deck.pptx` — 31-slide widescreen (16:9) PowerPoint translation with native vector diagrams, tables, hyperlinks, and speaker notes.
- `scripts/build_deck.py` — Reproducible `python-pptx` script used to generate `agentic-sdlc-deck.pptx`.
- `.github/workflows/pages.yml` — GitHub Actions CI/CD workflow that validates and deploys the presentation to GitHub Pages on pushes to `main`.

## Rebuilding the PowerPoint Deck

```bash
pip install python-pptx
python3 scripts/build_deck.py
```
