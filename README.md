# Sempro Consulting Deck — AI Skill (v2.1)

Custom AI Skill untuk **Antigravity** (dan kompatibel dengan format `SKILL.md` agent lain) yang menghasilkan presentasi **Seminar Proposal (Sempro)**, sidang skripsi, dan *consulting pitch deck* dalam format **`.pptx` 100% editable** dengan estetika **McKinsey Editorial & Executive Multi-Module** — padat informasi, tipografi modern, dan **bebas gaya AI-slop yang kosong/hampa**.

## Fitur Utama (v2.1)

- **Chrome ultra-tipis & kepadatan tinggi (~80–88%)**: Top stepper pill horizontal + footer hairline tipis memberi ruang konten maksimal.
- **8 Layout Modular v2 (McKinsey & Executive Brief)** + 10 layout legacy v1:
  - Deep-Navy Editorial Cover (`build_mckinsey_cover`)
  - Borderless 3-Col Mechanism Table + KPI raksasa (`build_mckinsey_mechanism_table`)
  - Trend Capsules → Inverted Pyramid Framework (`build_mckinsey_urgency_funnel`)
  - Full Deep-Navy Concentric Onion Diagram + 4 Dark Cards (`build_mckinsey_dark_concentric`)
  - `Temuan 1–4` + 4×4 Shaded Quadrant Heatmap & Legend (`build_mckinsey_findings_matrix`)
  - Dual Time-Series Chart + 7-Stage Gradient Timeline w/ `Luaran` (`build_mckinsey_chart_timeline`)
  - 50/50 Dark-Navy Synthesis Left + Dual Horizontal Grouped Bars Right (`build_mckinsey_split_dark_charts`)
  - Ultra-Dense 4-Module Executive Brief w/ PDCA Table (`build_executive_dense_overview`)
- **Tipografi Modern (`FONT_PRESETS`) + OpenXML Tracking**:
  - `modern-geometric` *(default)*: **`Poppins` + `Open Sans`**
  - `editorial-mckinsey`: `Sitka Display` + `Open Sans`
  - `bold-corporate`: `Montserrat` + `Open Sans`
- **28 Ikon Vektor 300-DPI & *Circular Medallions*** (`scripts/icon_kit.py`) — tanpa emoji norak.
- **Generator Grafik 300-DPI** (`scripts/chart_kit.py`) — otomatis membaca *Office CloudFonts* lokal jika tersedia.
- **Otomatisasi *Visual QA*** (`scripts/render_slides.ps1`) — ekspor tiap slide ke PNG `1920x1080` via Microsoft PowerPoint COM (Windows).

## Contoh Hasil (`.pptx`)

Lihat langsung file hasil build 8 slide (data ilustratif demo) di:
[`examples/Sempro_McKinsey_V2.pptx`](./examples/Sempro_McKinsey_V2.pptx)

---

## Cara Install (Sekali Jalan)

### 1. Clone ke folder skill Antigravity

**Global (aktif di semua proyek):**

* **Windows (PowerShell):**
  ```powershell
  git clone https://github.com/Barredev/sempro-consulting-deck.git "$HOME\.gemini\config\skills\sempro-consulting-deck"
  ```
* **macOS / Linux:**
  ```bash
  git clone https://github.com/Barredev/sempro-consulting-deck.git ~/.gemini/config/skills/sempro-consulting-deck
  ```

**Per-Proyek (khusus satu folder skripsi / kerja kelompok):**

Clone atau salin ke `<folder-proyek>/.agents/skills/sempro-consulting-deck`.

### 2. Install dependensi Python

```bash
pip install python-pptx matplotlib numpy pillow
```

### 3. Font (Opsional namun Disarankan)

Default skill memakai **`Poppins` + `Open Sans`**.
- Di **Google Slides** atau **Microsoft 365 / Office CloudFonts**, font ini otomatis tersedia.
- Jika PowerPoint lokal Anda belum menampilkan `Poppins` / `Open Sans`, unduh gratis dari Google Fonts atau minta agent memakai preset alternatif saat build.

### 4. Catatan Visual QA

- **Windows + Microsoft PowerPoint**: `scripts/render_slides.ps1` otomatis mengekspor slide ke PNG resolusi tinggi untuk pengecekan layout.
- **macOS / Linux / tanpa PowerPoint**: Pembuatan file `.pptx` tetap berjalan 100% normal; untuk pratinjau PNG bisa menggunakan LibreOffice (`soffice --headless --convert-to pdf`).

---

## Cara Pakai di Antigravity

Setelah terpasang, buka **chat baru** di Antigravity dan kirim prompt seperti:

> *"Buatkan PPT Sempro gaya McKinsey 8 slide dari draft Bab 1–3 saya ini. Pakai preset font `modern-geometric` dan tema `mckinsey-blue`."*

Atau sebutkan preset lain: `editorial-mckinsey` (`Sitka Display` + `Open Sans`) atau `bold-corporate` (`Montserrat` + `Open Sans`).

## Update ke Versi Terbaru

```bash
git -C ~/.gemini/config/skills/sempro-consulting-deck pull
```

## Struktur Repository

```text
sempro-consulting-deck/
├── SKILL.md                         # Instruksi utama & trigger skill
├── README.md                        # Panduan instalasi & penggunaan
├── references/
│   ├── design-system.md             # Palet warna, grid v2.1, typography presets
│   └── sempro-archetypes.md         # Alur 8 slide & batas kata
├── scripts/
│   ├── deck_kit.py                  # Builder PPTX editable (v2.1 + v1 legacy)
│   ├── chart_kit.py                 # Generator grafik 300-DPI Matplotlib
│   ├── icon_kit.py                  # 28 ikon vektor & circular medallions
│   ├── render_slides.ps1            # Ekspor PNG via PowerPoint COM (Visual QA)
│   └── demo_sempro_verify.py        # Skrip verifikasi demo v1
└── examples/
    └── Sempro_McKinsey_V2.pptx      # Contoh deck 8 slide (data ilustratif)
```
