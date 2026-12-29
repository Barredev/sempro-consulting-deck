---
name: sempro-consulting-deck
description: >-
  Use this skill whenever the user asks to create, redesign, outline, or improve
  a Seminar Proposal (Sempro), sidang proposal, thesis/skripsi proposal, academic
  research presentation, or consulting-style pitch deck (McKinsey PDF / UI / ITB
  executive report aesthetic) in PowerPoint (.pptx) so it is dense, editorial,
  multi-module, data-driven, and completely free of sparse generic AI-slop cards.
  Triggers on "sempro", "seminar proposal", "sidang proposal", "presentasi skripsi",
  "deck konsulting", "PPT tidak polos", "anti AI slop", "gaya McKinsey",
  "filetype:pdf mckinsey", "terlalu kosong/hampa", or "buatkan PPT proposal penelitian".
---

# Sempro Consulting Deck — v2.1 (Modern McKinsey & Executive Multi-Module)

Build **ultra-dense, publication-grade, 100% editable `.pptx` Seminar Proposal (Sempro)** decks modeled directly on real **McKinsey PDF reports (`filetype:pdf mckinsey`)**, top Indonesian university thesis decks (UI/ITB), and executive multi-module briefs — **ZERO hollow AI-slop cards and ZERO stiff dated fonts**.

## Core v2.1 Standards (Anti-Empty, Fluid Typography)

1. **Ultra-Slim Chrome, Maximum Exhibit Space** — Replace bulky headers/footers with a sleek 7–9 pill top progress stepper (`y=0.13"..0.35"`, `5.6pt`, airy tracking `+50`), **Poppins Bold** sentence-case action title (`15.6–17.2pt`, tight tracking `-25`), 1–2 line synthesis subtitle, and a razor-thin hairline footer (`y=7.18"..7.42"`).
2. **High Purposeful Fill (~80–88%)** — Never leave big padded empty boxes. Every slide stacks **2–4 tightly integrated visual exhibits** (hairline tables, circular icon medallions, black circular `›` connectors, inverted funnels, concentric onion diagrams, 4×4 quadrant heatmaps, stacked charts + timelines, PDCA tables).
3. **Fluid Modern Typography Pairing (`FONT_PRESETS`)** — Default **`modern-geometric`** (`Poppins` display/KPIs + `Open Sans` body) avoids the stiff `Georgia + Segoe UI` look. Alternate presets: **`editorial-mckinsey`** (`Sitka Display` slender serif + `Open Sans`) and **`bold-corporate`** (`Montserrat` + `Open Sans`). Chart fonts auto-load locally cached Office CloudFonts.
4. **Rhythmic Slide Polarity** — Alternate **Pure White Editorial** slides, **Full Deep-Navy (`#0B1E3B`)** showcase slides, and **50/50 Dark-Navy / Crisp-White Split** slides.
5. **Data, Citations & Visual QA Always** — Every quantitative claim carries a citation (or `[Data Ilustrasi]` marker in demos). Always render all slides to `1920x1080` PNG via `render_slides.ps1` and inspect every PNG with `read_file` before delivery.

## Required Reading (Progressive Disclosure)

- Visual tokens, v2 geometry, typography & polarity: [references/design-system.md](./references/design-system.md)
- Canonical v2 8–10 slide flow & density budgets: [references/sempro-archetypes.md](./references/sempro-archetypes.md)

## Scripts

- [scripts/icon_kit.py](./scripts/icon_kit.py) — 28 crisp 300-DPI vector icons + `save_medallion_icon()` (solid royal/sky/white circular medallions).
- [scripts/chart_kit.py](./scripts/chart_kit.py) — 300-DPI McKinsey chart factories (`save_quadrant_heatmap_matrix`, `save_timeseries_with_callout`, `save_horizontal_grouped_bar`, `save_donut_gauge`, `save_pie_breakdown`, plus v1 `save_mini_kpi_bar`, `save_stacked_horizontal_100`, `save_regression_errorbar`, `save_grouped_comparison_bar`).
- [scripts/deck_kit.py](./scripts/deck_kit.py) — 8 **v2 McKinsey/Executive builders** (`build_mckinsey_cover`, `build_mckinsey_mechanism_table`, `build_mckinsey_urgency_funnel`, `build_mckinsey_dark_concentric`, `build_mckinsey_findings_matrix`, `build_mckinsey_chart_timeline`, `build_mckinsey_split_dark_charts`, `build_executive_dense_overview`) plus v1 legacy builders for compatibility.
- [scripts/render_slides.ps1](./scripts/render_slides.ps1) — Exports `.pptx` slides to `1920x1080` PNG via local PowerPoint COM.

## Default 5-Step Production Workflow

1. **Extract Evidence & SCQA** from the user's Bab 1–3 draft/PDF (mark missing numbers `[Perlu Data: ...]`, never fabricate real citations).
2. **Plan Rhythmic v2 Blueprint** using the 8 v2 builders in `references/sempro-archetypes.md` — alternate White / Dark-Navy / Split slides; never repeat consecutive layouts.
3. **Generate High-DPI Assets** (`icon_kit.py` medallions + `chart_kit.py` exhibits) into the project's `assets/` folder.
4. **Build Editable `.pptx`** with `python -B` using `THEMES["mckinsey-blue"]` (default) or customized dark/royal/accent tokens.
5. **Mandatory Visual QA Loop**: Export all slides via `render_slides.ps1`, read EVERY `slide_XX.png`, verify high density + zero overlap/clipping + crisp contrast, fix any flaws, and re-verify.
