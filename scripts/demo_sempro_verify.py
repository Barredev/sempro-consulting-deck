"""End-to-end 9-slide Indonesian Sempro demo & verification script.

Usage:
    python -B demo_sempro_verify.py --out path/to/demo_sempro.pptx
"""
import argparse
import sys
from pathlib import Path
import numpy as np

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from icon_kit import save_icon
from chart_kit import (
    save_mini_kpi_bar,
    save_stacked_horizontal_100,
    save_regression_errorbar,
)
from deck_kit import (
    get_theme,
    new_presentation,
    build_cover_sempro,
    build_context_split_kpi,
    build_context_pyramid_objective,
    build_gap_analysis_matrix,
    build_state_of_the_art_matrix,
    build_methodology_pipeline,
    build_chart_plus_insight,
    build_dual_chart_comparison,
    build_timeline_luaran,
)


def generate_assets(asset_dir: Path, theme: dict[str, str]) -> dict[str, str]:
    asset_dir.mkdir(parents=True, exist_ok=True)
    assets: dict[str, str] = {}

    # Crisp flat vector icons (no emojis!)
    icon_specs = [
        ("leaf", theme["success"], theme["accent"]),
        ("globe", theme["primary"], theme["secondary"]),
        ("chart_up", theme["primary"], theme["accent"]),
        ("database", theme["primary"], theme["secondary"]),
        ("search", theme["primary"], theme["accent"]),
        ("layers", theme["secondary"], theme["accent"]),
        ("flask", theme["primary"], theme["success"]),
        ("target", theme["primary"], theme["accent"]),
        ("book", theme["primary"], theme["secondary"]),
        ("check", theme["success"], theme["accent"]),
        ("clock", theme["primary"], theme["accent"]),
    ]
    for name, c1, c2 in icon_specs:
        assets[f"icon_{name}"] = save_icon(name, asset_dir / f"icon_{name}.png", color=c1, accent=c2)

    # Chart 1: Mini vertical KPI bar (Slide 2 - Latar Belakang)
    assets["chart_mini_kpi"] = save_mini_kpi_bar(
        categories=["Negara A", "Negara B", "Indonesia"],
        values=[488, 188, 126],
        unit_label="juta ha",
        out_path=asset_dir / "chart_mini_kpi.png",
        bar_colors=[theme["primary"], theme["secondary"], theme["accent"]],
    )

    # Chart 2: Regression + min-max error bars (Slide 7 - Data Awal)
    rng = np.random.default_rng(42)
    labels_age = [
        "Thn 0-A", "Thn 0-B", "Thn 1-A", "Thn 1-B", "Thn 2-A", "Thn 2-B",
        "Thn 3-A", "Thn 3-B", "Thn 4-A", "Thn 4-B", "Thn 5-A", "Thn 5-B", "Hutan"
    ]
    idx = np.arange(len(labels_age))
    uav_mean = np.array([0.14, 0.17, 0.21, 0.23, 0.25, 0.29, 0.30, 0.33, 0.34, 0.35, 0.36, 0.37, 0.40])
    uav_min = np.clip(uav_mean - rng.uniform(0.10, 0.18, len(labels_age)), 0.02, 1.0)
    uav_max = np.clip(uav_mean + rng.uniform(0.08, 0.15, len(labels_age)), 0.0, 0.72)
    gee_mean = np.array([0.22, 0.26, 0.31, 0.34, 0.37, 0.39, 0.41, 0.43, 0.44, 0.45, 0.46, 0.45, 0.48])
    assets["chart_ndvi_reg"] = save_regression_errorbar(
        x_labels=labels_age,
        y_mean=uav_mean.tolist(),
        y_min=uav_min.tolist(),
        y_max=uav_max.tolist(),
        y_secondary_mean=gee_mean.tolist(),
        primary_label="UAV",
        secondary_label="Sentinel-2 GEE",
        ylabel="Nilai NDVI (Ilustrasi)",
        out_path=asset_dir / "chart_ndvi_reg.png",
        poly_deg=2,
        primary_color=theme["primary"],
        secondary_color=theme["success"],
    )

    # Chart 3 & 4: Dual 100% horizontal stacked bars (Slide 8 - Evaluasi Komparatif)
    plots = [
        "Blok Utara 2024", "Blok Barat 2024", "Blok Tengah 2023", "Blok Timur 2023",
        "Blok Selatan 2022", "Lereng A 2022", "Lereng B 2021", "Zona A 2021",
        "Zona B 2020", "Zona C 2020", "Konservasi 1", "Hutan Alam Ref."
    ]
    health_series = {
        "Sangat Rentan": [18, 15, 14, 12, 10, 8, 9, 6, 5, 4, 2, 1],
        "Kurang Sehat":  [22, 20, 18, 16, 15, 12, 11, 10, 8, 6, 4, 3],
        "Cukup":         [32, 30, 31, 29, 28, 27, 25, 22, 20, 18, 14, 10],
        "Sehat":         [20, 25, 26, 29, 31, 35, 34, 38, 40, 42, 46, 48],
        "Sangat Sehat":  [8, 10, 11, 14, 16, 18, 21, 24, 27, 30, 34, 38],
    }
    density_series = {
        "Terbuka":       [24, 22, 19, 17, 14, 12, 10, 8, 6, 5, 3, 2],
        "Jarang":        [26, 24, 22, 21, 18, 17, 15, 12, 11, 8, 6, 4],
        "Sedang":        [28, 29, 31, 30, 33, 31, 32, 30, 28, 26, 22, 16],
        "Rapat":         [16, 18, 20, 22, 24, 27, 28, 31, 33, 35, 39, 43],
        "Sangat Rapat":  [6, 7, 8, 10, 11, 13, 15, 19, 22, 26, 30, 35],
    }
    assets["chart_health_stack"] = save_stacked_horizontal_100(
        labels=plots,
        series_dict=health_series,
        title="Klasifikasi Kesehatan Vegetasi per Blok (PUP)",
        subtitle="% luas plot berdasarkan kategori kesehatan kanopi (data ilustrasi demo)",
        out_path=asset_dir / "chart_health_stack.png",
        show_segment_labels=True,
    )
    assets["chart_density_stack"] = save_stacked_horizontal_100(
        labels=plots,
        series_dict=density_series,
        title="Klasifikasi Kerapatan Vegetasi per Blok (PUP)",
        subtitle="% luas plot berdasarkan kategori kerapatan tajuk (data ilustrasi demo)",
        out_path=asset_dir / "chart_density_stack.png",
        show_segment_labels=True,
    )
    return assets


def build_demo(out_pptx: str | Path, theme_name: str = "navy-gold"):
    out_path = Path(out_pptx).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    theme = get_theme(theme_name)
    assets = generate_assets(out_path.parent / "assets", theme)

    tabs = ["Pendahuluan", "Tinjauan Pustaka", "Metodologi", "Data Awal", "Jadwal & Luaran"]
    logos = ("PRODI BIO", "ITB / KAMPUS")

    prs = new_presentation()

    # Slide 1 — Cover Sempro
    build_cover_sempro(
        prs, theme,
        kicker="Seminar Proposal Skripsi · 2026",
        title="EVALUASI KESEHATAN & KERAPATAN VEGETASI PASCA-TAMBANG BERBASIS UAV, SENTINEL-2 (GEE), DAN PUP",
        subtitle="Integrasi pemantauan multi-skala untuk mempercepat verifikasi keberhasilan reklamasi tahap awal (0–5 tahun). [Catatan: Deck Demo Template — data bersifat ilustratif]",
        metadata=[
            ("Peneliti / NIM", "Nama Mahasiswa  ·  NIM 106XXXXXX"),
            ("Program Studi", "S1 Rekayasa / Sains Lingkungan"),
            ("Dosen Pembimbing", "Dr. Nama Pembimbing, S.Si., M.Si."),
            ("Jadwal Seminar", "Januari 2027  ·  Ruang Sidang Utama"),
        ],
        institution="FAKULTAS / SEKOLAH\nPROGRAM STUDI\nINSTITUSI PENDIDIKAN",
    )

    # Slide 2 — Latar Belakang (Split KPI + Risk Branch + Dashed Callout)
    build_context_split_kpi(
        prs, theme,
        title="LATAR BELAKANG",
        tabs=tabs, active_tab="Pendahuluan", page_label="02/09",
        left_lead="Ekosistem hutan tropis berperan penting sebagai **habitat keanekaragaman hayati**, **penyangga daerah aliran sungai**, serta **pengontrol iklim dan manfaat ekonomi** *(Contoh Sitasi, 2024)*.",
        chart_path=assets["chart_mini_kpi"],
        hero_kpi_value="10%",
        hero_kpi_title="NEGARA KE-3",
        hero_kpi_sub="Porsi luas hutan tropis dunia\ndan cakupan vegetasi nasional",
        hero_source="Sumber: Data Ilustrasi Demo (2024)",
        cards_header="Kekayaan Ekosistem & Nilai Strategis",
        icon_cards=[
            {"icon_path": assets["icon_leaf"], "value": "25 ribu", "label": "Jenis flora potensial\ndalam kawasan tropis"},
            {"icon_path": assets["icon_globe"], "value": "200 ribu", "label": "Jenis fauna yang bergantung\npada integritas kanopi"},
            {"icon_path": assets["icon_chart_up"], "value": "17–23%", "label": "Target kontribusi penurunan\nemisi sektor kehutanan"},
        ],
        cards_source="Sumber: Contoh Literatur Referensi (2023) — ilustrasi tampilan",
        right_lead="...Namun, kawasan hutan menghadapi berbagai !!tekanan & degradasi lahan!!.",
        threat_kpi_big="30.8",
        threat_kpi_unit="juta ha",
        threat_kpi_desc="Estimasi cakupan area\nterdampak gangguan\n(data ilustrasi demo)",
        threat_source="Sumber: Ilustrasi Demo (2024)",
        factors=[
            "Konversi Pertanian & Perkebunan",
            "Penebangan Liar (Illegal Logging)",
            "Aktivitas Pertambangan  [Fokus Riset]",
            "Kebakaran Hutan & Lahan",
        ],
        focal_factor_idx=2,
        effort_label="Upaya Pemulihan Saat Ini",
        effort_lines=[
            "Pengelolaan Lahan Berkelanjutan",
            "Penegakan Regulasi Lingkungan",
            "Reboisasi & Reklamasi Pascatambang",
            "Monitoring Multi-Skala Berbasis Data",
            "Belum terintegrasi secara kuantitatif!",
        ],
        effort_source="Sumber: Sintesis Awal Peneliti (2026)",
        logo_labels=logos,
    )

    # Slide 3 — Objektif & Landasan Regulasi (Flow + 4-Tier Pyramid + Target Banner)
    build_context_pyramid_objective(
        prs, theme,
        title="OBJEKTIF & KONTEKS PENELITIAN",
        tabs=tabs, active_tab="Pendahuluan", page_label="03/09",
        entity_badge="Objek & Lokasi Studi",
        entity_title="Kawasan Reklamasi Pascatambang",
        entity_desc="Area revegetasi **umur 0–5 tahun** dibandingkan terhadap **hutan alam rujukan** untuk menilai konvergensi struktur dan fungsi ekosistem secara objektif.",
        flow_steps=[
            "Menerapkan praktik terbaik industri dalam pengelolaan **keberlanjutan** operasi pascatambang",
            "Menjamin pemulihan **keanekaragaman hayati** dan kualitas kanopi pada zona konservasi",
            "Mengukur performa vegetasi secara berkala melalui **integrasi citra spasial & plot lapangan**",
        ],
        flow_pills=["Restorasi", "Rehabilitasi", "Reklamasi"],
        pyramid_tiers=[
            {"label": "Enrichment", "desc": "Pengayaan jenis lokal untuk memulihkan **struktur, fungsi, dan dinamika** menuju ekosistem hutan alami."},
            {"label": "Zona Studi", "desc": "Plot reklamasi **0–5 tahun** berdampingan dengan **hutan alam referensi** yang tidak terganggu."},
            {"label": "SDGs No. 15", "desc": "Mendukung pengelolaan **ekosistem darat berkelanjutan**, restorasi lahan terdegradasi, dan konservasi hayati."},
            {"label": "UU No. 32/2009 &\nPermen LHK", "desc": "Landasan hukum **perlindungan lingkungan hidup** dan standar evaluasi keberhasilan reklamasi tambang."},
        ],
        target_banner_text="Target pemantauan **integratif** dan penanaman vegetasi lokal bulanan untuk mempercepat validasi reklamasi",
        target_banner_num="1.000",
        source_note="Sumber: Kerangka regulasi & ilustrasi konteks instansi mitra [Sesuaikan dengan data aktual proposal]",
        logo_labels=logos,
    )

    # Slide 4 — Sintesis Konseptual & Gap Analysis (4-Column Matrix + Rotated Divider + Red RQ Cards)
    build_gap_analysis_matrix(
        prs, theme,
        title="SINTESIS KONSEPTUAL & GAP ANALYSIS",
        tabs=tabs, active_tab="Pendahuluan", page_label="04/09",
        lead_note="Alur logika **SCQA** yang menghubungkan **komplikasi kondisi ideal**, !!permasalahan empiris!!, dan **akar penyebab** menjadi 4 rumusan masalah yang terukur:",
        complication_cards=[
            "Program reklamasi membutuhkan **indikator pemulihan vegetasi** yang objektif, cepat, dan mampu memantau area luas secara berkala.",
            "Metode tunggal (lapangan saja atau satelit saja) memiliki **bias resolusi spasial** serta biaya survei yang tinggi bila tidak dikalibrasi.",
        ],
        problem_cards=[
            "Belum tersedia **studi komparatif terintegrasi** yang menyandingkan UAV, Sentinel-2 (GEE), dan PUP pada reklamasi umur 0–5 tahun.",
            "Belum ada **ambang parameter** kesehatan dan kerapatan kanopi untuk menilai kesiapan suksesi menuju hutan alami.",
        ],
        root_cause_cards=[
            "Perbedaan **resolusi spasial & spektral** antar sensor (UAV cm vs Sentinel-2 10 m) belum dikuantifikasi pada kanopi muda.",
            "Target penanaman rutin belum disertai **protokol monitoring terstandar** yang mudah direplikasi per blok umur.",
        ],
        research_questions=[
            "Bagaimana nilai & tren NDVI berbasis UAV dan Sentinel-2 (GEE) pada lahan reklamasi umur 0–5 tahun?",
            "Bagaimana distribusi kesehatan & kerapatan vegetasi berdasarkan data lapangan PUP dibanding hutan alami?",
            "Seberapa besar deviasi & korelasi NDVI antara UAV, Sentinel-2 (GEE), dan kondisi aktual PUP?",
            "Rekomendasi protokol monitoring multi-skala apa yang paling efektif untuk tahap awal reklamasi?",
        ],
        logo_labels=logos,
    )

    # Slide 5 — State of the Art (Styled Comparison Matrix + Badges + Highlighted Row)
    build_state_of_the_art_matrix(
        prs, theme,
        title="STATE OF THE ART & POSISI PENELITIAN",
        tabs=tabs, active_tab="Tinjauan Pustaka", page_label="05/09",
        action_takeaway="**Kebaruan Riset:** Mayoritas studi terdahulu hanya memakai **1–2 sumber data** secara terpisah. Penelitian ini memadukan **UAV + Sentinel-2 (GEE) + PUP** sekaligus pada rentang umur **0–5 tahun** untuk kalibrasi lintas skala.",
        columns=["Peneliti (Tahun)", "Objek / Konteks", "Metode Utama", "Gap / Keterbatasan", "UAV", "GEE", "PUP"],
        rows=[
            ["Studi A (2021)*", "Revegetasi lahan bekas tambang", "Analisis Sentinel-2 (NDVI)", "Tidak menangkap celah kanopi mikro", "✗", "✓", "✗"],
            ["Studi B (2022)*", "Hutan sekunder tropis", "Ortomosaik UAV multispektral", "Cakupan luas terbatas, tanpa deret waktu", "✓", "✗", "◐"],
            ["Studi C (2023)*", "Area reklamasi umur >7 thn", "Evaluasi Plot Ukur Permanen", "Biaya tinggi & tidak fokus umur awal", "✗", "✗", "✓"],
            ["Studi D (2024)*", "Koridor restorasi riparian", "Perbandingan UAV vs Sentinel-2", "Belum tervalidasi langsung oleh PUP", "✓", "✓", "✗"],
            ["Penelitian Ini (2026)", "Reklamasi awal 0–5 thn + Ref.", "Integrasi UAV, GEE & PUP", "Kalibrasi bias spasial & protokol terpadu", "✓", "✓", "✓"],
        ],
        col_widths=[1.85, 2.55, 2.55, 3.00, 0.70, 0.70, 0.70],
        highlight_last_row=True,
        source_note="*Baris Studi A–D adalah placeholder ilustrasi demo; ganti dengan sitasi jurnal primer asli pada naskah Sempro.",
        logo_labels=logos,
    )

    # Slide 6 — Metodologi Pipeline (5 Chevron Stages + Aligned Detail Cards)
    build_methodology_pipeline(
        prs, theme,
        title="METODOLOGI & ALUR PENELITIAN",
        tabs=tabs, active_tab="Metodologi", page_label="06/09",
        lead_text="Rancangan riset **kuantitatif komparatif** dilaksanakan dalam **5 tahap terstruktur** dengan validasi silang antar metode penginderaan jauh dan pengukuran lapangan.",
        stages=[
            {
                "title": "Akuisisi Data",
                "icon_path": assets["icon_database"],
                "input": "Batas blok 0–5 thn & peta hutan referensi",
                "method": "Pemotretan UAV, ekstraksi Sentinel-2 (GEE), survei PUP",
                "params": "Cloud cover <15%; GSD UAV <5 cm/px",
                "output": "Dataset mentah spasial & tabel lapangan",
            },
            {
                "title": "Pra-Pemrosesan",
                "icon_path": assets["icon_layers"],
                "input": "Citra UAV, citra Sentinel-2, koordinat GPS plot",
                "method": "Orthomosaic, masking awan, coregistration CRS",
                "params": "RMSE registrasi <0.5 piksel referensi",
                "output": "Raster terkalibrasi & shapefile plot",
            },
            {
                "title": "Ekstraksi Indeks",
                "icon_path": assets["icon_flask"],
                "input": "Band NIR & Red tiap sensor serta metrik tajuk",
                "method": "Perhitungan NDVI & klasifikasi 5 kelas RAG",
                "params": "Ambang kelas sehat, sedang, dan terbuka",
                "output": "Peta & statistik kesehatan/kerapatan",
            },
            {
                "title": "Uji Komparasi",
                "icon_path": assets["icon_search"],
                "input": "Nilai NDVI UAV, GEE, dan skor kondisi PUP",
                "method": "Regresi polinomial, ANOVA/Kruskal-Wallis, bias",
                "params": "α = 0.05; R², RMSE, dan MAE antar skala",
                "output": "Model hubungan & selisih antar metode",
            },
            {
                "title": "Rekomendasi",
                "icon_path": assets["icon_target"],
                "input": "Sintesis temuan, biaya akuisisi & akurasi",
                "method": "Evaluasi trade-off resolusi vs cakupan waktu",
                "params": "Efisiensi monitoring bulanan/tahunan",
                "output": "Protokol monitoring reklamasi terpadu",
            },
        ],
        bottom_qa_note="**Quality Control & Validasi:** Seluruh titik PUP diverifikasi **double-check GPS**, ekstraksi GEE memakai median komposit bebas awan, dan seluruh skrip analisis **reproducible** *(Python / GEE Code Editor)*.",
        logo_labels=logos,
    )

    # Slide 7 — Data Awal / Regresi + Dedicated 'Insight:' Sidebar (Modeled on Slide 4.1)
    build_chart_plus_insight(
        prs, theme,
        title="4.1  PERBANDINGAN AWAL NDVI: UAV vs SENTINEL-2 (GEE)",
        tabs=tabs, active_tab="Data Awal", page_label="07/09",
        lead_takeaway="Rata-rata **NDVI** kedua metode menunjukkan **tren meningkat dari Tahun 0 ke Tahun 5** — dengan ++UAV naik +0.23++ dan ++GEE naik +0.23++ mendekati referensi hutan alam *(data ilustrasi demo)*.",
        chart_path=assets["chart_ndvi_reg"],
        insights=[
            "Nilai **NDVI UAV** rata-rata **0.10 lebih rendah** dibanding **Sentinel-2 (GEE)** akibat sensitivitas terhadap celah kanopi mikro.",
            "Resolusi tinggi UAV menangkap **bayangan, tanah terbuka, dan patch kosong**, sehingga variasi rentang min–max jauh lebih lebar.",
            "Sebaliknya, **Sentinel-2 (10 m)** merata-ratakan pantulan spektral dalam satu piksel, menghasilkan nilai NDVI yang tampak lebih halus.",
            "Regresi polinomial orde 2 menunjukkan **pertumbuhan positif moderat** pada fase awal sebelum mulai melandai mendekati hutan alam.",
            "^^Implikasi Monitoring:^^ Gunakan **UAV** untuk audit detail tingkat blok dan **GEE** untuk pemantauan temporal skala luas.",
        ],
        source_note="Sumber: Simulasi visualisasi data ilustrasi demo (2026) — ganti dengan hasil pengolahan data lapangan asli.",
        logo_labels=logos,
        section_kicker="Data Awal · Validasi Tren Multi-Skala",
    )

    # Slide 8 — Dual 100% Horizontal Stacked Bar Comparison (Modeled on Slide 03 PUP)
    build_dual_chart_comparison(
        prs, theme,
        title="4.2  EVALUASI KESEHATAN & KERAPATAN VEGETASI (PUP)",
        tabs=tabs, active_tab="Data Awal", page_label="08/09",
        left_headline="Pada blok umur **0–2 tahun**, kategori !!kurang sehat & rentan mencapai 35–40%!!, lalu membaik tajam menjadi **<10% pada blok konservasi** *(data ilustrasi demo)*.",
        left_chart_path=assets["chart_health_stack"],
        right_headline="Kerapatan tajuk bergerak dari dominasi **terbuka/jarang (42–50%)** pada awal reklamasi menuju ++rapat–sangat rapat (>65%)++ mendekati hutan alam.",
        right_chart_path=assets["chart_density_stack"],
        bottom_synthesis="**Sintesis Komparatif:** Pemulihan **kesehatan vegetasi** berlangsung lebih cepat dibanding **kerapatan tajuk** — menegaskan perlunya evaluasi kedua indikator secara simultan.",
        source_note="Sumber: Simulasi data Plot Ukur Permanen (ilustrasi demo) · Skala warna semantik RAG (Merah = kritis, Hijau = optimal).",
        logo_labels=logos,
    )

    # Slide 9 — Jadwal Riset (Gantt) & Target Luaran
    build_timeline_luaran(
        prs, theme,
        title="JADWAL PENELITIAN & TARGET LUARAN",
        tabs=tabs, active_tab="Jadwal & Luaran", page_label="09/09",
        months=["Bulan 1", "Bulan 2", "Bulan 3", "Bulan 4", "Bulan 5", "Bulan 6"],
        tasks=[
            ("Studi literatur & perizinan", 1, 1, "prep"),
            ("Kalibrasi instrumen & pilot PUP", 1, 2, "prep"),
            ("Akuisisi UAV & survei lapangan", 2, 3, "field"),
            ("Ekstraksi citra Sentinel-2 (GEE)", 2, 3, "field"),
            ("Pra-pemrosesan & indeks NDVI", 3, 4, "analysis"),
            ("Uji statistik & validasi bias", 4, 5, "analysis"),
            ("Penyusunan naskah & revisi", 5, 6, "prep"),
            ("Target Sidang Akhir & Luaran", 6, 6, "milestone"),
        ],
        luaran_cards=[
            {"icon_path": assets["icon_book"], "title": "Naskah Skripsi", "desc": "Laporan komprehensif analisis multi-skala reklamasi 0–5 tahun."},
            {"icon_path": assets["icon_globe"], "title": "Peta Tematik NDVI", "desc": "Atlas spasial kesehatan & kerapatan vegetasi per blok umur."},
            {"icon_path": assets["icon_check"], "title": "SOP Monitoring", "desc": "Panduan praktis kombinasi survei UAV, GEE, dan plot PUP."},
            {"icon_path": assets["icon_clock"], "title": "Draf Publikasi", "desc": "Manuskrip artikel ilmiah untuk jurnal nasional/prosiding."},
        ],
        readiness_banner="**Kesiapan Pelaksanaan:** Metodologi tervalidasi  ·  Alur pengolahan GEE & Python siap pakai  ·  Target selesai tepat waktu dalam **6 bulan**.",
        logo_labels=logos,
    )

    prs.save(str(out_path))
    print(f"SAVED DEMO DECK: {out_path} ({len(prs.slides)} slides, theme={theme_name})")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", required=True, help="Output .pptx file path")
    parser.add_argument("--theme", default="navy-gold", choices=["navy-gold", "emerald-navy"])
    args = parser.parse_args()
    build_demo(args.out, theme_name=args.theme)
