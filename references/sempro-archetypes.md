# Sempro Archetypes v2.0 — McKinsey & Executive Multi-Module Flow

Canonical 8-slide high-density Sempro sequence using the v2 builders in `scripts/deck_kit.py` (with zero consecutive repeated layouts and strong dark/light/split visual rhythm).

| Slide | Polarity | Top Stepper Active | Builder Function | Modules Combined |
| :---: | :---: | :--- | :--- | :--- |
| **01** | **Dark Navy** | *(Cover)* | `build_mckinsey_cover` | Architectural right bars + Georgia title + abstract strip + 4-col metadata + chapter bar |
| **02** | White | `LATAR BELAKANG` | `build_mckinsey_mechanism_table` | Borderless 3-col hairline table: 4 circular medallions + `›` arrows + prose + Georgia KPIs |
| **03** | White | `URGENSI` | `build_mckinsey_urgency_funnel` | 4 descending trend capsules -> `›` -> 3-tier inverted pyramid + full-width takeaway box |
| **04** | **Dark Navy** | `FOKUS` | `build_mckinsey_dark_concentric` | Nested concentric onion diagram (`N -> 4 Tema`) + 4 dense dark-blue cards w/ medallions |
| **05** | White | `TEMUAN` | `build_mckinsey_findings_matrix` | 4 Georgia `Temuan 1–4` blocks + dashed `›` + 4×4 shaded heatmap + 4×4 legend grid |
| **06** | White | `METODOLOGI` | `build_mckinsey_chart_timeline` | Dual time-series chart w/ inline callout pill + 7-stage gradient horizontal timeline |
| **07** | **50/50 Split** | `ANALISIS` | `build_mckinsey_split_dark_charts` | Dark-navy synthesis left (2 medallion blocks) + 2 black/sky-blue horizontal grouped bars right |
| **08** | White (Exec) | `IMPLEMENTASI` | `build_executive_dense_overview` | Overview + 3-col icon matrix + 6-step box grid + amber callout + KPI/donut + pie + 6-row PDCA table |

## Tight Word Budgets (v2 Dense Exhibits)

- **Title (Georgia)**: 5–12 words, sentence case, *actionable* conclusion or sharp question.
- **Subtitle**: 16–28 words (max 2 tight lines).
- **Mechanism Table Row**: Name 2–4 words; Explanation 22–34 words; KPI 1–2 tokens (`59%`, `14 hari`, `↓32%`); KPI note 12–20 words.
- **Funnel Tier Desc**: Title 2–4 words; Body 14–22 words.
- **Dark Concentric Card**: Title 4–9 words; Desc 20–32 words.
- **Temuan Block**: Thesis 8–14 words; 1–2 empirical bullets 12–20 words each.
- **7-Stage Timeline Card**: Period 1–2 words; Desc 12–20 words.
- **Executive PDCA Table**: 6 crisp operational rows (`No | Kategori | Risiko | Tindakan | PIC`), 5–10 words per cell.
