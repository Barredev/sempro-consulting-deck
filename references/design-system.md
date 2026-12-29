# Design System v2.0 — True McKinsey Editorial & Executive Multi-Module

Specifications derived directly from high-density **McKinsey PDF reports (`filetype:pdf mckinsey`)**, top Indonesian university thesis defense decks (UI/ITB), and executive operations briefs (United Tractors–style dense modules).

## 1. Canvas & Chrome Geometry (16:9 Widescreen `13.333" × 7.500"`)

- **Outer safe margins**: `x = 0.38"` left & right (`content_w = 12.573"`).
- **Top Stepper Chrome (`y = 0.13" .. 0.35"`)**: 7–9 sleek horizontal pill tabs (`5.8pt` bold uppercase). Active pill = solid `#0B1E3B` (white slides) or `#38BDF8` (dark slides).
- **Editorial Headline (`y = 0.41" .. 0.79"`)**: **Georgia Bold** sentence-case action title (`17.5–19.0pt`).
- **Synthesis Subtitle (`y = 0.79" .. 1.12"`)**: **Segoe UI** `8.1pt`, 1–2 crisp lines stating the *so-what*.
- **Razor Hairline Divider**: `y = 1.15"` (`0.75pt`).
- **Content Safe Zone**: `y = 1.22" .. 7.12"` (**`5.90"` usable height!** — >1.2" taller than v1).
- **Hairline Footer (`y = 7.18" .. 7.43"`)**: Left citation (`6.4pt`), right institution + slide number (`6.5pt` bold).

## 2. Primary Theme: `mckinsey-blue`

| Token | Hex | Usage |
| :--- | :--- | :--- |
| `canvas` | `#FFFFFF` | Light editorial slides |
| `dark_bg` | `#0B1E3B` | Cover, full dark exhibit, left split panel |
| `dark_card` | `#132E57` | Stacked dark-blue cards on `#0B1E3B` slides |
| `dark_border` | `#284B82` | Crisp hairline borders on dark slides |
| `primary` | `#0B1E3B` | Georgia headlines, active pills, primary series |
| `royal` | `#1D4ED8` | `Temuan` labels, medallions, mid-tier funnels |
| `mid_blue` | `#2563EB` | Gradient step connectors |
| `sky` | `#38BDF8` | Secondary chart series, dark-mode highlights |
| `primary_soft` | `#EFF6FF` | Subtle takeaway tint |
| `accent` | `#F59E0B` | Executive amber (PDCA table header, donut gauge, callouts) |
| `accent_soft` | `#FEF3C7` | Highlighted synthesis callout box |
| `alert` | `#DC2626` | Critical KPIs, negative deficits |
| `success` | `#16A34A` | Positive status badges |
| `text` | `#111827` | Dense analytical body text |
| `muted` | `#64748B` | Axis labels, footers, captions |

*(Legacy themes `navy-gold` and `emerald-navy` remain available inside `deck_kit.py`.)*

## 3. Typography Presets (`FONT_PRESETS`, v2.1)

Avoid stiff `Georgia Bold + Segoe UI` defaults (especially `Segoe UI` sub-10pt stretched word spacing in PowerPoint). Select via `get_theme(name, font_preset=...)`:

| Preset | Display / KPI Font | Body Font | Best For |
| :--- | :--- | :--- | :--- |
| **`modern-geometric`** *(default)* | `Poppins` | `Open Sans` | Crisp, smooth, modern UI/ITB consulting decks & Google Slides |
| **`editorial-mckinsey`** | `Sitka Display` | `Open Sans` | Slender high-fashion editorial serif academic reports |
| **`bold-corporate`** | `Montserrat` | `Open Sans` | Strong executive pitch decks & engineering proposals |

- **OpenXML Tracking (`spc`)**:
  - Large display headings (`>=16.5pt`): tight `-25` (`-0.25pt`) so headlines feel cohesive.
  - Uppercase stepper pills, kickers & micro-tags: airy `+50` to `+65`.
- **Scale**:
  - Cover Title: `24.0–26.8pt` Bold
  - Slide Action Title: `15.6–17.2pt` Bold
  - Hero KPI Callout (Table Col 3): `19.0–22.5pt` Bold
  - `Temuan 1–4` / Section Subheaders: `10.5–12.5pt` Bold
  - Subtitle: `8.1pt` · Dense Body: `7.5–8.4pt` · Timeline/PDCA: `6.1–7.5pt` · Stepper/Footer: `5.6–6.5pt`

*(Matplotlib charts in `chart_kit.py` automatically register cached Office CloudFonts from `%LOCALAPPDATA%\Microsoft\FontCache\4\CloudFonts\` so chart typography matches slide typography seamlessly.)*

## 4. Inline Rich Markup Syntax (`add_rich_paragraph`)

- `**text**` -> Bold `primary`
- `!!text!!` -> Bold `alert` crimson
- `++text++` -> Bold `success` green
- `^^text^^` -> Bold `accent` amber
- `*text*` -> Italic `muted` (academic terms, citations)

## 5. Density & Anti-AI-Slop Checklist (v2.0)

- [ ] Target **78–88% purposeful canvas fill** — no big empty card interiors.
- [ ] Every slide combines **≥2 distinct visual modules** (e.g., medallion table + KPIs, chart + 7-stage timeline, dark concentric diagram + stacked cards, findings list + 4×4 heatmap + legend, 4-module executive dashboard).
- [ ] **No text inside rotated trapezoids/triangles** — always overlay unrotated circular icon medallions.
- [ ] **Slide polarity rhythm**: never make 8 consecutive flat white slides. Mix White, Full Dark-Navy, and 50/50 Split.
- [ ] Zero default PowerPoint drop shadows (`shadow.inherit = False`).
