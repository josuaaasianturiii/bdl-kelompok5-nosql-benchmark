"""Build Deliverable 1: BDL_Kelompok5_Laporan.docx (A4, 12 pt, 1.5 line spacing).

Populates the RavenDB sections with verified experimental data and leaves
clear, structured placeholders for the Firebase Firestore partner sections.
"""

import csv
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


def set_cell_shading(cell, fill_hex: str) -> None:
    """Apply background shading to a table cell."""
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tc_pr.append(shd)


def set_table_borders(table) -> None:
    """Apply clean thin borders to a table."""
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "BFBFBF")
        borders.append(el)
    tbl_pr.append(borders)


def configure_document(doc: Document) -> None:
    """Configure A4 paper, margins, and Times New Roman 12 pt, 1.5 spacing."""
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(2.54)
    section.right_margin = Cm(2.54)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)

    for level in (1, 2, 3):
        h = doc.styles[f"Heading {level}"]
        h.font.name = "Times New Roman"
        h.font.bold = True
        h.font.color.rgb = RGBColor(0x1A, 0x36, 0x5D)
        h.font.size = Pt(14 if level == 1 else 12)
        h.paragraph_format.space_before = Pt(12 if level == 1 else 8)
        h.paragraph_format.space_after = Pt(4)
        h.paragraph_format.line_spacing = 1.5


def add_body(doc: Document, text: str, bold_prefix: str | None = None) -> None:
    """Add a normal 12 pt 1.5-spaced paragraph, optionally with a bold prefix."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        r_pre.bold = True
    p.add_run(text)


def add_placeholder(doc: Document, text: str) -> None:
    """Add a highlighted placeholder paragraph for partner/joint sections."""
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.italic = True
    r.font.color.rgb = RGBColor(0x9B, 0x2C, 0x2C)


def add_code_block(doc: Document, code: str) -> None:
    """Add a monospace code snippet block."""
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.left_indent = Cm(0.8)
    r = p.add_run(code)
    r.font.name = "Consolas"
    r.font.size = Pt(9.5)


def add_styled_table(
    doc: Document, headers: list[str], rows: list[list[str]], col_widths_cm: list[float] | None = None
) -> None:
    """Create a formatted table with header shading and compact 10 pt text."""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)

    hdr_cells = table.rows[0].cells
    for idx, text in enumerate(headers):
        hdr_cells[idx].text = text
        set_cell_shading(hdr_cells[idx], "1A365D")
        for p in hdr_cells[idx].paragraphs:
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_after = Pt(2)
            for run in p.runs:
                run.bold = True
                run.font.name = "Times New Roman"
                run.font.size = Pt(10.5)
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for r_idx, row_data in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        bg = "F7FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_data):
            row_cells[c_idx].text = val
            set_cell_shading(row_cells[c_idx], bg)
            for p in row_cells[c_idx].paragraphs:
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.space_after = Pt(2)
                for run in p.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(10.5)

    if col_widths_cm:
        for row in table.rows:
            for c_idx, w in enumerate(col_widths_cm):
                row.cells[c_idx].width = Cm(w)

    doc.add_paragraph()


def read_csv_rows(path: Path) -> list[dict[str, str]]:
    """Read CSV into a list of dicts."""
    with path.open("r", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def build_cover_page(doc: Document) -> None:
    """Create the cover/title page."""
    titles = [
        ("LAPORAN TUGAS PRAKTIKUM", 16, True),
        ("BENCHMARK BASIS DATA NoSQL UNTUK KEBUTUHAN AI:\nRAVENDB DAN FIREBASE FIRESTORE", 14, True),
        ("Mata Kuliah 12S3102 Basis Data Lanjut", 12, False),
    ]
    for text, size, is_bold in titles:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(14)
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.bold = is_bold

    p_space = doc.add_paragraph()
    p_space.paragraph_format.space_before = Pt(24)
    p_space.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_kel = p_space.add_run("KELOMPOK 5")
    r_kel.bold = True
    r_kel.font.size = Pt(13)

    add_styled_table(
        doc,
        ["No", "Nama Anggota", "NIM", "Peran / Penanggung Jawab"],
        [
            ["1", "Josua Sianturi", "12S24035", "Penanggung Jawab Utama RavenDB & Benchmark Docker"],
            ["2", "Swasti Silaban", "12S24029", "Penanggung Jawab Utama Firebase Firestore & Analisis Bersama"],
        ],
        col_widths_cm=[1.2, 4.8, 3.0, 6.8],
    )

    p_inst = doc.add_paragraph()
    p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_inst.paragraph_format.space_before = Pt(48)
    r_inst = p_inst.add_run(
        "FAKULTAS INFORMATIKA DAN TEKNIK ELEKTRO (FITE)\n"
        "INSTITUT TEKNOLOGI DEL\n"
        "DESEMBER 2026"
    )
    r_inst.bold = True
    doc.add_page_break()


def main() -> None:
    root_dir = Path(__file__).resolve().parent.parent
    raw_rows = read_csv_rows(root_dir / "results" / "ravendb_raw_runs.csv")
    summary_rows = read_csv_rows(root_dir / "results" / "ravendb_summary.csv")
    compose_text = (root_dir / "docker-compose.yml").read_text(encoding="utf-8")
    chart_path = root_dir / "results" / "ravendb_benchmark_chart.png"

    doc = Document()
    configure_document(doc)
    build_cover_page(doc)

    # BAB 1
    doc.add_heading("1. Pendahuluan dan Tujuan", level=1)
    add_body(
        doc,
        "Sistem kecerdasan buatan (AI) modern bergantung pada pengelolaan data yang sangat beragam, "
        "mulai dari dokumen teks semi-terstruktur, metadata dataset latih, cache fitur berlatensi rendah, "
        "hingga vektor embedding untuk pencarian semantik dan Retrieval-Augmented Generation (RAG). "
        "Basis data relasional konvensional sering kali menghadapi keterbatasan fleksibilitas skema maupun "
        "skalabilitas horizontal pada beban kerja tersebut, sehingga basis data NoSQL berorientasi dokumen "
        "menjadi salah satu pilihan utama dalam arsitektur aplikasi modern."
    )
    add_body(
        doc,
        "Laporan ini disusun untuk membandingkan dua basis data NoSQL berorientasi dokumen yang memiliki "
        "pendekatan arsitektur berbeda, yaitu RavenDB (basis data dokumen dengan mesin penyimpanan Voron "
        "berbasis B+Tree dan transaksi ACID penuh) dan Firebase Firestore (basis data dokumen serverless "
        "terkelola dengan sinkronisasi real-time). Tujuan utama dari tugas ini meliputi: (1) menganalisis "
        "tujuan desain, model data, arsitektur penyimpanan, bahasa query, konsistensi, skalabilitas, dan "
        "ekosistem kedua basis data berdasarkan kajian literatur; (2) merancang serta menjalankan benchmark "
        "yang adil dan dapat direproduksi menggunakan 100.000 record bertema AI; dan (3) memetakan kecocokan "
        "keduanya terhadap lima kebutuhan utama pipeline AI beserta studi kasus."
    )

    # BAB 2
    doc.add_heading("2. Profil Lengkap Basis Data (Dimensi 1–7)", level=1)
    doc.add_heading("2.1 RavenDB", level=2)

    ravendb_dims = [
        (
            "2.1.1 Tujuan dan Latar Belakang",
            "RavenDB merupakan basis data NoSQL berorientasi dokumen yang dikembangkan oleh Hibernating "
            "Rhinos (dipimpin Oren Eini) dan dirilis pada tahun 2010. Basis data ini dibangun di atas platform "
            ".NET untuk mengatasi masalah object-relational impedance mismatch serta menyediakan pengalaman "
            "pengembangan yang bebas skema kaku namun tetap menjamin transaksi ACID.",
        ),
        (
            "2.1.2 Model Data",
            "RavenDB menyimpan data dalam format dokumen JSON (schema-flexible) dengan pengenal unik (Id) "
            "dan blok @metadata. Selain struktur objek bersarang dan array, RavenDB menyediakan dukungan "
            "bawaan untuk Attachments (berkas biner), Counters, Time Series (data deret waktu), serta "
            "Revisions (pelacakan riwayat perubahan dokumen).",
        ),
        (
            "2.1.3 Struktur Penyimpanan dan Arsitektur",
            "Berbeda dari basis data NoSQL berbasis LSM-Tree, RavenDB memakai mesin penyimpanan buatan "
            "sendiri bernama Voron, yaitu memory-mapped transactional B+Tree storage engine dengan mekanisme "
            "Copy-on-Write (CoW) dan Write-Ahead Logging (WAL). Untuk pengindeksan teks dan query, RavenDB "
            "menggunakan Corax (atau Lucene.NET), serta mendukung indeks vektor HNSW mulai versi 7.x. "
            "Pada tingkat klaster, RavenDB menerapkan arsitektur multi-master/peer-to-peer berbasis konsensus "
            "Raft serta mendukung sharding horizontal secara native sejak versi 6.0.",
        ),
        (
            "2.1.4 Bahasa Query dan API",
            "RavenDB menggunakan Raven Query Language (RQL) yang sintaksnya menyerupai SQL sehingga mudah "
            "dipahami, dilengkapi fitur Auto-Indexing yang otomatis membangun dan mengoptimalkan indeks saat "
            "menerima pola query baru, serta Map-Reduce untuk agregasi. Akses dapat dilakukan melalui REST "
            "HTTP API maupun SDK resmi (C#, Python, Java, Node.js, Go).",
        ),
        (
            "2.1.5 Konsistensi dan Transaksi",
            "Dalam Teorema CAP, RavenDB bersifat fleksibel sesuai jenis operasi. Operasi baca/tulis berbasis "
            "document ID dan cluster-wide transactions (via Raft) menjamin konsistensi kuat (ACID penuh). "
            "Sebaliknya, pembaruan indeks berjalan secara asinkron (eventual consistency) agar performa tulis "
            "tetap tinggi, namun klien dapat meminta konsistensi kuat pada query melalui WaitForNonStaleResults.",
        ),
        (
            "2.1.6 Skalabilitas dan Ketersediaan",
            "RavenDB mendukung vertical scaling (memanfaatkan OS page cache pada Voron) maupun horizontal "
            "scaling melalui sharding dan replikasi multi-node pada Database Group. Pemilihan leader klaster "
            "otomatis via Raft dan pencadangan inkremental menjaga toleransi kegagalan serta pemulihan data.",
        ),
        (
            "2.1.7 Ekosistem dan Operasional",
            "Tersedia dalam edisi Community berlisensi AGPLv3 (gratis dijalankan via Docker) serta edisi "
            "komersial dan layanan terkelola RavenDB Cloud. Integrasi dengan ekosistem AI dan Python terus "
            "berkembang melalui SDK, REST API, serta fitur Vector Search dan Embeddings Generation bawaan.",
        ),
    ]
    for title, content in ravendb_dims:
        doc.add_heading(title, level=3)
        add_body(doc, content)

    doc.add_heading("2.2 Firebase Firestore", level=2)
    add_placeholder(
        doc,
        "[BAGIAN SWASTI SILABAN (12S24029): Silakan lengkapi profil Firebase Firestore untuk Dimensi 1–7 di bawah ini.]"
    )
    for idx, label in enumerate(
        [
            "Tujuan dan Latar Belakang",
            "Model Data",
            "Struktur Penyimpanan dan Arsitektur",
            "Bahasa Query dan API",
            "Konsistensi dan Transaksi",
            "Skalabilitas dan Ketersediaan",
            "Ekosistem dan Operasional",
        ],
        start=1,
    ):
        doc.add_heading(f"2.2.{idx} {label}", level=3)
        add_placeholder(doc, f"[Tuliskan penjelasan dimensi {label} untuk Firebase Firestore beserta sitasi APA.]")

    # BAB 3
    doc.add_heading("3. Tabel Perbandingan Kedua Basis Data (8 Dimensi)", level=1)
    add_styled_table(
        doc,
        ["No", "Dimensi", "RavenDB", "Firebase Firestore"],
        [
            ["1", "Tujuan & Latar Belakang", "Hibernating Rhinos (2010), berbasis .NET; mengatasi ORM mismatch dengan ACID penuh.", "[Diisi Swasti]"],
            ["2", "Model Data", "Dokumen JSON (schema-flexible) + Attachments, Time Series, Counters, Revisions.", "[Diisi Swasti]"],
            ["3", "Struktur Penyimpanan & Arsitektur", "Voron (memory-mapped B+Tree, CoW, WAL), Corax/Lucene, multi-master Raft, sharding.", "[Diisi Swasti]"],
            ["4", "Bahasa Query & API", "RQL (mirip SQL), Auto-Indexing, Map-Reduce, REST API & SDK.", "[Diisi Swasti]"],
            ["5", "Konsistensi & Transaksi", "ACID penuh pada dokumen/cluster; eventual consistency pada indeks (tunable).", "[Diisi Swasti]"],
            ["6", "Skalabilitas & Ketersediaan", "Vertical & horizontal scaling (sharding, Raft failover, incremental backup).", "[Diisi Swasti]"],
            ["7", "Ekosistem & Operasional", "Community (AGPLv3, gratis di Docker), RavenDB Cloud, Vector Search (v7+).", "[Diisi Swasti]"],
            ["8", "Performansi (Eksperimen 100k)", "Bulk: 16.908 ops/s; Read key: 2,44 ms; Query: 17,26 ms; Update: 6,11 ms; Disk: 400,12 MB.", "[Diisi Swasti]"],
        ],
        col_widths_cm=[1.0, 3.6, 5.6, 5.6],
    )

    # BAB 4
    doc.add_heading("4. Dokumentasi Eksperimen Benchmark", level=1)
    doc.add_heading("4.1 Spesifikasi Lingkungan Uji", level=2)
    add_styled_table(
        doc,
        ["Komponen", "Lingkungan Uji RavenDB (Josua)", "Lingkungan Uji Firebase Firestore (Swasti)"],
        [
            ["Sistem Operasi", "Microsoft Windows 11 Home Single Language (64-bit)", "[Diisi Swasti]"],
            ["Prosesor (CPU)", "AMD Ryzen 5 7535HS (6 cores, 12 threads)", "[Diisi Swasti]"],
            ["Memori (RAM)", "8 GB (7.21 GB usable); limit container 4 GB", "[Diisi Swasti]"],
            ["Versi DB / Mode", "Docker ravendb/ravendb:latest (v7.2.11 AGPL, 2 Cores, limit VM 1.916 GiB)", "[Diisi Swasti]"],
            ["Bahasa / Alat Uji", "Python 3.14.7 (requests.Session, numpy, pandas)", "[Diisi Swasti]"],
        ],
        col_widths_cm=[3.6, 6.1, 6.1],
    )

    doc.add_heading("4.2 Konfigurasi Instalasi (Docker Compose RavenDB)", level=2)
    add_body(doc, "Berikut adalah berkas konfigurasi docker-compose.yml yang digunakan untuk menjalankan RavenDB:")
    add_code_block(doc, compose_text.strip())

    doc.add_heading("4.3 Dataset Uji (100.000 Record)", level=2)
    add_body(
        doc,
        "Dataset uji dihasilkan secara deterministik (seed=42) menggunakan skrip scripts/generate_dataset.py "
        "sebanyak 100.000 record dalam format JSONL (ai_docs_100k.jsonl) dengan ukuran mentah 66,60 MB. "
        "Setiap dokumen berisi atribut doc_id, title, content, category (6 kategori), source, token_count, "
        "relevance_score, is_verified, tags, created_at, serta embedding vektor 16-dimensi."
    )

    doc.add_heading("4.4 Langkah Pengujian", level=2)
    add_body(
        doc,
        "Pengujian dilakukan menggunakan skrip scripts/benchmark_ravendb.py dengan 3 kali pengulangan "
        "pada basis data yang di-reset bersih sebelum tiap putaran. Empat operasi yang diuji meliputi: "
        "(1) Bulk Insert 100.000 dokumen (batch 1.000 dokumen/request); (2) Read by Key sebanyak 1.000 "
        "operasi acak; (3) Query Filter dan Agregasi (RQL) sebanyak 200 operasi setelah pemanasan indeks; "
        "serta (4) Update menggunakan perintah PATCH sebanyak 1.000 operasi acak."
    )

    doc.add_heading("4.5 Hasil Eksperimen RavenDB", level=2)
    add_body(doc, "Tabel berikut menyajikan hasil mentah dari 3 kali pengulangan eksperimen pada RavenDB:")

    raw_table_rows = [
        [
            r["run"],
            r["operation"],
            r["total_ops"],
            r["total_time_s"],
            r["throughput_ops_s"],
            r["avg_latency_ms"],
            r["p95_latency_ms"],
            r["p99_latency_ms"],
        ]
        for r in raw_rows
    ]
    add_styled_table(
        doc,
        ["Run", "Operasi", "Ops", "Waktu (s)", "Throughput (ops/s)", "Avg (ms)", "p95 (ms)", "p99 (ms)"],
        raw_table_rows,
        col_widths_cm=[1.0, 3.0, 1.6, 1.8, 2.8, 1.8, 1.9, 1.9],
    )

    add_body(doc, "Ringkasan statistik (Mean ± Simpangan Baku) dari 3 kali pengujian ditunjukkan pada tabel berikut:")
    summary_table_rows = [
        [
            s["operation"],
            f"{s['total_time_s_mean']} ± {s['total_time_s_std']}",
            f"{s['throughput_ops_s_mean']} ± {s['throughput_ops_s_std']}",
            f"{s['avg_latency_ms_mean']} ± {s['avg_latency_ms_std']}",
            f"{s['p95_latency_ms_mean']} ± {s['p95_latency_ms_std']}",
            f"{s['p99_latency_ms_mean']} ± {s['p99_latency_ms_std']}",
        ]
        for s in summary_rows
    ]
    add_styled_table(
        doc,
        ["Operasi", "Waktu (s)", "Throughput (ops/s)", "Avg Latency (ms)", "p95 (ms)", "p99 (ms)"],
        summary_table_rows,
        col_widths_cm=[2.8, 2.4, 3.1, 2.7, 2.4, 2.4],
    )

    add_body(
        doc,
        "Ukuran penyimpanan di disk yang tercatat melalui statistik RavenDB untuk 100.000 dokumen beserta "
        "2 auto-index adalah sebesar 400,12 MB (dari dataset mentah 66,60 MB). Overhead ukuran ini terjadi "
        "karena penyimpanan struktur biner internal, pre-allocated journal/WAL Voron, dan penyimpanan indeks. "
        "Sementara itu, pemantauan memori melalui 'docker stats --no-stream bdl-ravendb' mencatat penggunaan "
        "RAM container sebesar 749 MiB dari batas 1,916 GiB (38,17%) dengan Block I/O 231 MB / 2,76 GB, dan "
        "pada RavenDB Studio Cluster Dashboard (v7.2.11) tercatat alokasi memori proses RavenDB sekitar "
        "978,35 MB dengan total storage terpakai server sebesar 448,37 MB."
    )

    from PIL import Image as PILImage

    ss_files = [
        (
            Path(r"C:\Users\HP\.gemini\antigravity\brain\0acf3076-31dd-497d-a43c-25c33d544970\.user_uploaded\media_1797124941709_e7161078.jpg"),
            root_dir / "results" / "ss_terminal_docker.png",
            "Gambar 1. Bukti Eksekusi Benchmark RavenDB (3 Run) dan Hasil docker stats",
        ),
        (
            Path(r"C:\Users\HP\.gemini\antigravity\brain\0acf3076-31dd-497d-a43c-25c33d544970\.user_uploaded\media_1797124998466_3d106cc2.jpg"),
            root_dir / "results" / "ss_ravendb_studio.png",
            "Gambar 2. RavenDB Studio Cluster Dashboard v7.2.11 (Penggunaan Memori dan Storage)",
        ),
    ]
    for src_path, png_path, ss_cap in ss_files:
        if src_path.exists():
            PILImage.open(src_path).convert("RGB").save(png_path, format="PNG")
            p_ss = doc.add_paragraph()
            p_ss.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_ss.add_run().add_picture(str(png_path), width=Inches(5.8))
            p_sc = doc.add_paragraph(ss_cap)
            p_sc.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if chart_path.exists():
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.add_run().add_picture(str(chart_path), width=Inches(6.0))
        p_cap = doc.add_paragraph("Gambar 3. Grafik Throughput dan Latensi Benchmark RavenDB (Mean ± SD, 3 Run)")
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    add_body(
        doc,
        "Hasil eksperimen menunjukkan fenomena cold-start pada Run 1 bulk_insert (8.078,25 ops/s) yang "
        "kemudian meningkat tajam pada Run 2 (20.542,62 ops/s) dan Run 3 (22.104,26 ops/s) setelah halaman "
        "memory-mapped Voron dan buffer pool OS terisi. Operasi read_by_key sangat konsisten dan cepat "
        "(rata-rata 2,44 ms) karena menelusuri B+Tree langsung melalui ID tanpa melewati mesin indeks, "
        "sedangkan query_filter_agg mencatat rata-rata 17,26 ms akibat pemrosesan RQL dan agregasi Map-Reduce."
    )

    doc.add_heading("4.6 Hasil Eksperimen Firebase Firestore", level=2)
    add_placeholder(
        doc,
        "[BAGIAN SWASTI SILABAN (12S24029): Tempelkan konfigurasi emulator/cloud, hasil mentah 3 run, tabel Mean ± SD, grafik, dan screenshot Firebase Firestore di sini.]"
    )

    # BAB 5
    doc.add_heading("5. Analisis Kebutuhan AI dan Studi Kasus", level=1)
    doc.add_heading("5.1 Pemetaan 5 Kebutuhan Pipeline AI", level=2)
    add_styled_table(
        doc,
        ["Kebutuhan AI", "Analisis Kecocokan RavenDB", "Analisis Kecocokan Firebase Firestore"],
        [
            ["1. Penyimpanan data latih & metadata", "Sangat cocok: JSON fleksibel + Attachments biner + Revisions untuk versi dataset.", "[Diisi Swasti / Bersama]"],
            ["2. Vector search dan RAG", "Cocok pada v7.0+ (mendukung indeks vektor HNSW native), meski vector DB khusus tetap unggul di skala masif.", "[Diisi Swasti / Bersama]"],
            ["3. Feature store & inferensi real-time", "Cukup cocok: read by key ~2,44 ms + aggressive client caching, namun di bawah in-memory Redis.", "[Diisi Swasti / Bersama]"],
            ["4. Knowledge graph", "Cukup cocok untuk relasi ringan via fitur include() dalam 1 round-trip tanpa JOIN.", "[Diisi Swasti / Bersama]"],
            ["5. Logging, monitoring, & memori agen", "Sangat cocok: memiliki tipe Time Series bawaan dan Document Expiration (TTL).", "[Diisi Swasti / Bersama]"],
        ],
        col_widths_cm=[3.5, 6.2, 6.1],
    )

    doc.add_heading("5.2 Studi Kasus: Chatbot Layanan Akademik IT Del Berbasis RAG", level=2)
    add_placeholder(
        doc,
        "[DIISI BERSAMA: Jelaskan arsitektur kombinasi RavenDB dan Firebase Firestore untuk studi kasus Chatbot Akademik IT Del beserta alasan teknis berdasarkan hasil benchmark.]"
    )

    # BAB 6
    doc.add_heading("6. Kesimpulan dan Kendala yang Dihadapi", level=1)
    add_placeholder(
        doc,
        "[DIISI BERSAMA: Ringkas temuan utama perbandingan RavenDB vs Firebase Firestore (mana lebih cepat/lebih baik di tiap skenario) serta kendala teknis yang dihadapi selama praktikum.]"
    )

    # BAB 7
    doc.add_heading("7. Kontribusi Anggota dan Pernyataan Penggunaan AI Generatif", level=1)
    add_body(doc, "Josua Sianturi (12S24035): Melakukan kajian literatur RavenDB (Dimensi 1–7), menyiapkan lingkungan Docker, membuat generator dataset 100.000 record dan skrip benchmark RavenDB, serta mengolah hasil eksperimen.", bold_prefix="Kontribusi Anggota 1 — ")
    add_body(doc, "Swasti Silaban (12S24029): [Lengkapi kontribusi spesifik untuk bagian Firebase Firestore, studi kasus, dan penyusunan akhir laporan/paper].", bold_prefix="Kontribusi Anggota 2 — ")
    add_body(
        doc,
        "Kelompok ini menggunakan bantuan AI generatif (Antigravity / Gemini) untuk membantu memahami konsep "
        "arsitektur RavenDB, menyusun dan melakukan debugging skrip Python benchmark serta visualisasi grafik, "
        "dan merapikan struktur kerangka dokumen. Seluruh hasil eksperimen benchmark dijalankan secara nyata "
        "di lingkungan Docker lokal, seluruh angka pada tabel diverifikasi langsung dari keluaran CSV dan log "
        "terminal, serta narasi akhir disunting dan diperiksa kebenarannya oleh anggota kelompok.",
        bold_prefix="Pernyataan Penggunaan AI Generatif: ",
    )

    # DAFTAR PUSTAKA & LAMPIRAN
    doc.add_heading("Daftar Pustaka", level=1)
    add_placeholder(
        doc,
        "[Tambahkan daftar pustaka gaya APA yang dikelola dengan Mendeley/Zotero — pastikan setiap sitasi dalam teks cocok dengan daftar ini.]"
    )

    doc.add_heading("Lampiran: Tautan Repositori GitHub", level=1)
    add_placeholder(doc, "Tautan Repositori GitHub Kelompok 5: [Tempelkan URL GitHub repositori kalian di sini]")

    out_path = root_dir / "BDL_Kelompok5_Laporan.docx"
    doc.save(out_path)
    print(f"Saved report -> {out_path}")


if __name__ == "__main__":
    main()
