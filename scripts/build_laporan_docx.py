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


def add_reference(doc: Document, parts: list[tuple[str, bool]]) -> None:
    """Satu entri daftar pustaka APA: parts = [(teks, miring?)], indentasi gantung 1,27 cm."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(1.27)
    p.paragraph_format.first_line_indent = Cm(-1.27)
    for text, italic in parts:
        run = p.add_run(text)
        run.italic = italic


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
            ["2", "Swasti Maristella Sihombing", "12S24030", "Penanggung Jawab Utama Firebase Firestore & Analisis Bersama"],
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
    results_dir = root_dir / "results"
    fs_raw_rows = read_csv_rows(results_dir / "firestore_raw_runs.csv")
    fs_summary_rows = read_csv_rows(results_dir / "firestore_summary.csv")
    fs_storage_rows = read_csv_rows(results_dir / "firestore_storage_stats.csv")
    fs = {r["operation"]: r for r in fs_summary_rows}

    def fmt_id(value: str, digits: int = 2) -> str:
        """Format angka gaya Indonesia: 1904.277 -> 1.904,28."""
        teks = f"{float(value):,.{digits}f}"
        return teks.replace(",", "_").replace(".", ",").replace("_", ".")

    def add_figure(path: Path, caption: str, width_in: float = 5.8) -> None:
        """Sisipkan gambar dari folder results/ beserta keterangannya (gagal jelas bila file hilang)."""
        if not path.exists():
            raise FileNotFoundError(f"Gambar tidak ditemukan: {path}")
        p_fig = doc.add_paragraph()
        p_fig.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_fig.add_run().add_picture(str(path), width=Inches(width_in))
        p_cap = doc.add_paragraph(caption)
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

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
            "Rhinos (dipimpin Oren Eini) dan dirilis pada tahun 2010 untuk mengatasi masalah object-relational "
            "impedance mismatch serta menyediakan pengelolaan data bebas skema kaku yang tetap menjamin "
            "transaksi ACID (Ciumac et al., 2026; Hibernating Rhinos, 2026b). Basis data ini dibangun secara "
            "native di atas platform .NET dan ditujukan untuk beban kerja aplikasi modern yang membutuhkan "
            "latensi rendah sekaligus konsistensi data yang kuat (Qaddara et al., 2025).",
        ),
        (
            "2.1.2 Model Data",
            "RavenDB menyimpan data dalam format dokumen JSON (schema-flexible) dengan pengenal unik (Id) "
            "dan blok @metadata (Ciumac et al., 2026). Selain struktur objek bersarang dan array, RavenDB "
            "menyediakan dukungan bawaan untuk Attachments (berkas biner), Counters, Time Series (data deret "
            "waktu), serta Revisions untuk pelacakan dan audit riwayat perubahan dokumen (Hibernating Rhinos, 2026a).",
        ),
        (
            "2.1.3 Struktur Penyimpanan dan Arsitektur",
            "Berbeda dari basis data NoSQL berbasis LSM-Tree, RavenDB memakai mesin penyimpanan buatan "
            "sendiri bernama Voron, yaitu memory-mapped transactional B+Tree storage engine dengan mekanisme "
            "Copy-on-Write (CoW) dan Write-Ahead Journal (WAL) untuk menjamin ketahanan data (Hibernating Rhinos, 2026b). "
            "Untuk pengindeksan teks dan query, RavenDB menggunakan mesin Corax (atau Lucene.NET), serta "
            "mendukung indeks vektor HNSW mulai versi 7.x untuk pencarian kemiripan semantik (Hibernating Rhinos, 2026f). "
            "Pada tingkat klaster, RavenDB menerapkan arsitektur multi-master/peer-to-peer berbasis konsensus "
            "Raft serta mendukung sharding horizontal secara native sejak versi 6.0 (Hibernating Rhinos, 2026e).",
        ),
        (
            "2.1.4 Bahasa Query dan API",
            "RavenDB menggunakan Raven Query Language (RQL) yang sintaksnya menyerupai SQL sehingga mudah "
            "dipahami, dilengkapi fitur Auto-Indexing yang otomatis membangun dan mengoptimalkan indeks saat "
            "menerima pola query baru, serta Map-Reduce untuk agregasi (Hibernating Rhinos, 2026c; 2026d). "
            "Akses dapat dilakukan melalui REST HTTP API maupun SDK resmi (C#, Python, Java, Node.js, Go) "
            "(Ciumac et al., 2026).",
        ),
        (
            "2.1.5 Konsistensi dan Transaksi",
            "Dalam Teorema CAP, RavenDB bersifat fleksibel sesuai jenis operasi. Operasi baca/tulis berbasis "
            "document ID pada tingkat simpul dan cluster-wide transactions (via konsensus Raft) menjamin "
            "konsistensi kuat (ACID penuh) (Hibernating Rhinos, 2026b; Qaddara et al., 2025). "
            "Sebaliknya, pembaruan indeks berjalan secara asinkron (eventual consistency) agar performa tulis "
            "tetap tinggi, namun klien dapat meminta konsistensi kuat pada query melalui WaitForNonStaleResults "
            "(Hibernating Rhinos, 2026d).",
        ),
        (
            "2.1.6 Skalabilitas dan Ketersediaan",
            "RavenDB mendukung vertical scaling (memanfaatkan OS page cache pada Voron) maupun horizontal "
            "scaling melalui sharding dan replikasi multi-node pada Database Group (Hibernating Rhinos, 2026b; 2026e). "
            "Pemilihan leader klaster otomatis via Raft dan pencadangan inkremental menjaga toleransi kegagalan "
            "serta pemulihan data pada klaster terdistribusi (Qaddara et al., 2025).",
        ),
        (
            "2.1.7 Ekosistem dan Operasional",
            "Tersedia dalam edisi Community berlisensi AGPLv3 (gratis dijalankan via Docker) serta edisi "
            "komersial dan layanan terkelola RavenDB Cloud (Ciumac et al., 2026). Integrasi dengan ekosistem "
            "AI dan Python terus berkembang melalui SDK, REST API, serta fitur Vector Search berbasis HNSW "
            "dan Embeddings Generation bawaan pada versi 7.x (Hibernating Rhinos, 2026f).",
        ),
    ]
    for title, content in ravendb_dims:
        doc.add_heading(title, level=3)
        add_body(doc, content)

    doc.add_heading("2.2 Firebase Firestore", level=2)
    firestore_dims = [
        (
            "2.2.1 Tujuan dan Latar Belakang",
            "Firebase Firestore merupakan basis data dokumen NoSQL serverless milik Google yang menyediakan "
            "notifikasi perubahan data secara real-time (Kesavan et al., 2023). Layanan ini ditujukan untuk "
            "aplikasi web dan mobile yang membutuhkan deployment cepat, penskalaan otomatis saat lonjakan beban, "
            "serta skema biaya pay-as-you-go (Shafiei et al., 2022). Firestore berakar dari Google Cloud Datastore "
            "(rilis 2008 di App Engine), berkembang setelah Google mengakuisisi Firebase pada 2014, lalu diluncurkan "
            "resmi pada 2019 sebagai penerus dengan model data dan mesin query yang lebih fleksibel (Kesavan et al., 2023).",
        ),
        (
            "2.2.2 Model Data",
            "Firestore menyimpan data dalam bentuk dokumen berisi pasangan field dan nilai yang dikelompokkan ke "
            "dalam koleksi, dan setiap dokumen dapat memiliki subkoleksi bersarang (Google, 2026a). Modelnya "
            "bersifat schemaless sehingga dokumen dalam satu koleksi boleh memiliki struktur field berbeda. "
            "Tipe data yang didukung mencakup string, number, boolean, timestamp, geopoint, bytes, array, map, "
            "dan vektor embedding, dengan batas ukuran maksimum 1 MiB per dokumen karena dioptimalkan untuk "
            "menyimpan banyak dokumen berukuran kecil (Google, 2026a; 2026d).",
        ),
        (
            "2.2.3 Struktur Penyimpanan dan Arsitektur",
            "Di balik layarnya, Firestore berjalan di atas infrastruktur Google Spanner (Kesavan et al., 2023). "
            "Setiap dokumen disimpan sebagai satu baris pada tabel Entities dan setiap entri indeks disimpan "
            "sebagai baris pada tabel IndexEntries, sementara Spanner membagi data ke tablet secara otomatis "
            "mengikuti beban. Arsitekturnya bersifat multi-tenant dengan penjadwalan fair-share antar-basis data, "
            "memakai mesin indeks serta query sendiri, dan mendukung replikasi antar-zona (regional) maupun "
            "antar-region (multi-region) untuk ketersediaan tinggi (Google, 2026g; Kesavan et al., 2023).",
        ),
        (
            "2.2.4 Bahasa Query dan API",
            "Firestore tidak menggunakan bahasa query berbasis teks seperti SQL, melainkan membangun query melalui "
            "SDK resmi (Python, Node.js, Java, Go, web, Android, iOS) maupun antarmuka REST dan gRPC (Kesavan et al., "
            "2023). Operasi yang tersedia meliputi filter, pengurutan, limit, agregasi count/sum/avg, serta "
            "listener real-time, tanpa dukungan JOIN maupun GROUP BY. Firestore membuat indeks otomatis per field "
            "(ascending dan descending) serta mendukung indeks komposit manual, sehingga latensi query bergantung "
            "pada ukuran hasil yang dikembalikan dan bukan jumlah total dokumen di koleksi (Google, 2026b; Kesavan et al., 2023).",
        ),
        (
            "2.2.5 Konsistensi dan Transaksi",
            "Query point-in-time pada Firestore bersifat strongly consistent dengan membaca pada timestamp terbaru "
            "(Kesavan et al., 2023). Transaksi ACID menerapkan isolasi serializable berdasarkan waktu commit "
            "(Google, 2026c). Pengendalian konkurensi memakai skema pesimistis pada library server dan optimistis "
            "pada SDK web/mobile, ditambah dukungan batched write atomik. Dalam Teorema CAP, Firestore cenderung "
            "berposisi CP karena mengutamakan konsistensi kuat bawaan Spanner (Kesavan et al., 2023).",
        ),
        (
            "2.2.6 Skalabilitas dan Ketersediaan",
            "Firestore melakukan penskalaan horizontal secara otomatis tanpa provisioning server (serverless), "
            "dengan kapasitas terkelola hingga jutaan query per detik dan ukuran data skala petabyte (Kesavan et al., "
            "2023). Replikasi multi-zona dan multi-region mendukung jaminan SLA sebesar 99,99% untuk konfigurasi "
            "regional serta 99,999% untuk multi-region, dilengkapi pencadangan dan point-in-time recovery (Google, 2026g).",
        ),
        (
            "2.2.7 Ekosistem dan Operasional",
            "Sebagai layanan proprietary terkelola di Google Cloud dan Firebase, Firestore tidak dapat di-self-host, "
            "meski pengembang dapat memakai Firebase Emulator untuk pengujian lokal. Model biayanya menghitung "
            "operasi baca, tulis, hapus, dan penyimpanan dengan kuota gratis harian sebesar 50.000 baca, 20.000 tulis, "
            "dan 1 GiB penyimpanan (Google, 2026d). Untuk kebutuhan AI, Firestore menyediakan pencarian vektor KNN "
            "(find_nearest), integrasi LangChain melalui FirestoreVectorStore dan FirestoreChatMessageHistory, serta "
            "SDK Python google-cloud-firestore (Google, 2026e; 2026f). Sejumlah studi empiris juga menguji "
            "performanya pada aplikasi mobile dan kesehatan berbasis cloud (Inupakutika et al., 2022; Kot & Smołka, "
            "2023; Semma et al., 2023).",
        ),
    ]
    for title, content in firestore_dims:
        doc.add_heading(title, level=3)
        add_body(doc, content)

    # BAB 3
    doc.add_heading("3. Tabel Perbandingan Kedua Basis Data (8 Dimensi)", level=1)
    add_styled_table(
        doc,
        ["No", "Dimensi", "RavenDB", "Firebase Firestore"],
        [
            ["1", "Tujuan & Latar Belakang", "Hibernating Rhinos (2010), berbasis .NET; mengatasi ORM mismatch dengan ACID penuh.", "Google (penerus Datastore; Firebase diakuisisi 2014, Firestore 2019); NoSQL serverless untuk aplikasi web/mobile real-time."],
            ["2", "Model Data", "Dokumen JSON (schema-flexible) + Attachments, Time Series, Counters, Revisions.", "Dokumen dalam koleksi/subkoleksi, schemaless; tipe termasuk map, array, geopoint, vektor; maks. 1 MiB/dokumen."],
            ["3", "Struktur Penyimpanan & Arsitektur", "Voron (memory-mapped B+Tree, CoW, WAL), Corax/Lucene, multi-master Raft, sharding.", "Di atas Google Spanner (dokumen & entri indeks = baris tabel, split tablet otomatis); multi-tenant; replikasi zona/region."],
            ["4", "Bahasa Query & API", "RQL (mirip SQL), Auto-Indexing, Map-Reduce, REST API & SDK.", "Query via SDK/REST/gRPC; filter, order, limit, count/sum/avg, listener real-time; tanpa JOIN/GROUP BY; indeks otomatis + komposit."],
            ["5", "Konsistensi & Transaksi", "ACID penuh pada dokumen/cluster; eventual consistency pada indeks (tunable).", "Konsistensi kuat (cenderung CP); transaksi ACID serializable; batched write atomik."],
            ["6", "Skalabilitas & Ketersediaan", "Vertical & horizontal scaling (sharding, Raft failover, incremental backup).", "Skala horizontal otomatis (serverless); SLA 99,99% regional / 99,999% multi-region; backup & PITR."],
            ["7", "Ekosistem & Operasional", "Community (AGPLv3, gratis di Docker), RavenDB Cloud, Vector Search (v7+).", "Proprietary terkelola (Google Cloud); pay-as-you-go + kuota gratis; emulator lokal; vector search KNN & LangChain."],
            ["8", "Performansi (Eksperimen 100k)", "Bulk: 16.908 ops/s; Read key: 2,44 ms; Query: 17,26 ms; Update: 6,11 ms; Disk: 400,12 MB.",
             f"Bulk: {fmt_id(fs['bulk_insert']['throughput_ops_s_mean'], 0)} ops/s; Read key: {fmt_id(fs['read_by_key']['avg_latency_ms_mean'])} ms; "
             f"Query: {fmt_id(fs['query_filter_agg']['avg_latency_ms_mean'])} ms (emulator); Update: {fmt_id(fs['update']['avg_latency_ms_mean'])} ms; "
             f"Storage (estimasi): {fmt_id(fs_storage_rows[-1]['estimated_doc_storage_mb'])} MB."],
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
            ["Sistem Operasi", "Microsoft Windows 11 Home Single Language (64-bit)", "Microsoft Windows 11 (64-bit), Lenovo IdeaPad Flex 5 14IAU7"],
            ["Prosesor (CPU)", "AMD Ryzen 5 7535HS (6 cores, 12 threads)", "Intel Core i3-1215U generasi ke-12 (6 cores, 8 threads, 1,20 GHz)"],
            ["Memori (RAM)", "8 GB (7.21 GB usable); limit container 4 GB", "8 GB (7,57 GB usable); limit container 4 GB, efektif 3,611 GiB (batas VM WSL2)"],
            ["Versi DB / Mode", "Docker ravendb/ravendb:latest (v7.2.11 AGPL, 2 Cores, limit VM 1.916 GiB)", "Docker bdl-firestore-emulator:14 (Firebase CLI 14 + Java 21, Firestore Emulator, 2 Cores)"],
            ["Bahasa / Alat Uji", "Python 3.14.7 (requests.Session, numpy, pandas)", "Python 3.14.4 (google-cloud-firestore, numpy, pandas)"],
        ],
        col_widths_cm=[3.6, 6.1, 6.1],
    )
    add_body(
        doc,
        "Keterbatasan lingkungan uji: RavenDB dan Firestore dijalankan pada dua laptop berbeda. "
        "Pengujian RavenDB memakai AMD Ryzen 5 7535HS dengan batas memori VM Docker 1,916 GiB, "
        "sedangkan pengujian Firestore Emulator memakai Intel Core i3-1215U dengan batas memori VM WSL2 3,611 GiB. "
        "Meski kedua container sama-sama dibatasi 2 CPU dan 4 GB pada docker-compose.yml, perbedaan arsitektur CPU "
        "serta batas memori VM memengaruhi kecepatan I/O disk, efisiensi memory-mapped Voron pada RavenDB, "
        "dan ruang heap JVM pada Firestore Emulator. Karena itu, hasil benchmark tidak sepenuhnya setara secara perangkat keras.",
    )

    doc.add_heading("4.2 Konfigurasi Instalasi (Docker Compose)", level=2)
    add_body(
        doc,
        "Berikut adalah berkas konfigurasi docker-compose.yml yang digunakan untuk menjalankan RavenDB (service "
        "ravendb) dan Firebase Firestore Emulator (service firestore). Kedua container diberi batas sumber daya "
        "yang sama, yaitu 2 CPU dan memori 4 GB, dan dijalankan bergantian agar tidak berbagi sumber daya:"
    )
    add_code_block(doc, compose_text.strip())
    add_body(
        doc,
        "Image Firestore Emulator dibangun dari berkas docker/firestore/Dockerfile berikut, dengan konfigurasi port "
        "pada docker/firestore/firebase.json (Firestore pada port 8085 dan Emulator UI pada port 4000):"
    )
    add_code_block(doc, (root_dir / "docker" / "firestore" / "Dockerfile").read_text(encoding="utf-8").strip())
    add_code_block(doc, (root_dir / "docker" / "firestore" / "firebase.json").read_text(encoding="utf-8").strip())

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
    add_body(
        doc,
        "Pengujian Firebase Firestore dilakukan menggunakan skrip scripts/benchmark_firestore.py terhadap Firestore "
        "Emulator dengan pustaka resmi google-cloud-firestore. Jumlah operasi, seed acak, dan format keluaran CSV "
        "dibuat sama dengan skrip RavenDB, dan seluruh dokumen dihapus melalui endpoint emulator sebelum tiap "
        "putaran. Terdapat tiga penyesuaian karena perbedaan desain Firestore: (1) Bulk Insert memakai WriteBatch "
        "berukuran 500 dokumen per batch sesuai batas satu batched write Firestore; (2) Firestore tidak memiliki "
        "GROUP BY, sehingga agregasi jumlah dokumen per kategori dijalankan sebagai 6 query count() dalam satu "
        "operasi; dan (3) emulator tidak menyediakan statistik disk, sehingga ukuran penyimpanan dihitung dengan "
        "rumus ukuran dokumen Firestore (tanpa indeks) dan memori diambil dari docker stats."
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

    # Screenshot diambil langsung dari folder results/ supaya skrip dapat dijalankan di laptop mana pun.
    add_figure(results_dir / "ss_terminal_docker.png",
               "Gambar 1. Bukti Eksekusi Benchmark RavenDB (3 Run) dan Hasil docker stats")
    add_figure(results_dir / "ss_ravendb_studio.png",
               "Gambar 2. RavenDB Studio Cluster Dashboard v7.2.11 (Penggunaan Memori dan Storage)")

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
    add_figure(results_dir / "ss_firestore_spesifikasi.png",
               "Gambar 4. Spesifikasi Laptop Pengujian Firebase Firestore", width_in=5.2)
    add_figure(results_dir / "ss_firestore_docker.png",
               "Gambar 5. Container bdl-firestore (Firestore Emulator) Berjalan di Docker Desktop")
    add_body(doc, "Tabel berikut menyajikan hasil mentah dari 3 kali pengulangan eksperimen pada Firebase Firestore Emulator:")
    add_styled_table(
        doc,
        ["Run", "Operasi", "Ops", "Waktu (s)", "Throughput (ops/s)", "Avg (ms)", "p95 (ms)", "p99 (ms)"],
        [
            [r["run"], r["operation"], r["total_ops"], r["total_time_s"], r["throughput_ops_s"],
             r["avg_latency_ms"], r["p95_latency_ms"], r["p99_latency_ms"]]
            for r in fs_raw_rows
        ],
        col_widths_cm=[1.0, 3.0, 1.6, 1.8, 2.8, 1.8, 1.9, 1.9],
    )
    add_body(doc, "Ringkasan statistik (Mean ± Simpangan Baku) dari 3 kali pengujian Firebase Firestore ditunjukkan pada tabel berikut:")
    add_styled_table(
        doc,
        ["Operasi", "Waktu (s)", "Throughput (ops/s)", "Avg Latency (ms)", "p95 (ms)", "p99 (ms)"],
        [
            [s["operation"],
             f"{s['total_time_s_mean']} ± {s['total_time_s_std']}",
             f"{s['throughput_ops_s_mean']} ± {s['throughput_ops_s_std']}",
             f"{s['avg_latency_ms_mean']} ± {s['avg_latency_ms_std']}",
             f"{s['p95_latency_ms_mean']} ± {s['p95_latency_ms_std']}",
             f"{s['p99_latency_ms_mean']} ± {s['p99_latency_ms_std']}"]
            for s in fs_summary_rows
        ],
        col_widths_cm=[2.8, 2.4, 3.1, 2.7, 2.4, 2.4],
    )
    mem = [r["container_mem_usage"] for r in fs_storage_rows]
    add_body(
        doc,
        f"Setiap putaran menyimpan {int(fs_storage_rows[-1]['count_of_documents']):,} dokumen".replace(",", ".")
        + f" dengan estimasi ukuran dokumen {fmt_id(fs_storage_rows[-1]['estimated_doc_storage_mb'])} MB "
        "(dihitung dengan rumus ukuran dokumen Firestore, tanpa ukuran indeks, sehingga tidak setara langsung dengan "
        "SizeOnDisk RavenDB). Penggunaan memori container setelah tiap putaran tercatat "
        + "; ".join(f"Run {i}: {m}" for i, m in enumerate(mem, start=1))
        + ". Pemantauan melalui 'docker stats --no-stream bdl-firestore' setelah pengujian mencatat 1,296 GiB dari "
        "batas 3,611 GiB (35,88%)."
    )
    add_figure(results_dir / "ss_firestore_terminal.png",
               "Gambar 6. Bukti Eksekusi Benchmark Firebase Firestore (3 Run) dan Ringkasan Mean ± SD")
    add_figure(results_dir / "ss_firestore_docker_stats.png",
               "Gambar 7. Penggunaan Memori Container bdl-firestore (docker stats)")
    add_figure(results_dir / "ss_firestore_emulator_ui.png",
               "Gambar 8. Koleksi AiDocs pada Firebase Emulator Suite (Contoh Dokumen doc_000000)")
    add_figure(results_dir / "firestore_benchmark_chart.png",
               "Gambar 9. Grafik Throughput dan Latensi Benchmark Firebase Firestore (Mean ± SD, 3 Run, Skala Log)",
               width_in=6.0)
    add_figure(results_dir / "comparison_benchmark_chart.png",
               "Gambar 10. Perbandingan RavenDB dan Firebase Firestore (Mean ± SD, 3 Run, Skala Log)",
               width_in=6.3)
    add_body(
        doc,
        "Analisis Hasil Firestore Emulator: Pertama, operasi query_filter_agg mencatat latensi rata-rata "
        "4.312,67 ± 964,98 ms (3.448,71 ms pada Run 1, 4.135,24 ms pada Run 2, dan 5.354,05 ms pada Run 3). "
        "Angka ini lambat karena Firestore Emulator berbasis Java di memori tidak menjalankan mesin indeks "
        "terdistribusi Google Spanner yang dipakai pada layanan produksi; dalam arsitektur aslinya, performa query "
        "Firestore bergantung pada ukuran hasil dan bukan jumlah total dokumen koleksi (Google, 2026b; Kesavan "
        "et al., 2023). Kedua, throughput bulk_insert meningkat bertahap dari 1.771,24 menjadi 1.826,75 lalu "
        "2.114,84 dok/s (rata-rata 1.904,28 ± 184,45 ops/s), menunjukkan efek warm-up JVM yang kecil dibanding "
        "lonjakan warm-up Voron pada RavenDB. Ketiga, operasi read_by_key (4,01 ± 1,23 ms) dan update "
        "(3,83 ± 0,31 ms) tetap stabil di kisaran 3 hingga 5 ms, dengan update lebih cepat dibanding RavenDB "
        "(6,11 ± 1,41 ms). Keempat, konsumsi memori container mencapai 1,296 GiB (35,88% dari batas 3,611 GiB), "
        "lebih besar daripada RavenDB (~450 MB) karena emulator menyimpan seluruh dokumen di memori JVM. Kelima, "
        "hasil ini dibatasi oleh pengujian emulator lokal tanpa latensi jaringan cloud serta perbedaan spesifikasi "
        "laptop uji."
    )

    doc.add_heading("4.7 Perbandingan Hasil Benchmark dengan Literatur", level=2)
    add_body(
        doc,
        "Hasil eksperimen RavenDB pada penelitian ini sejalan dengan temuan Ciumac et al. (2026) yang menguji "
        "RavenDB dan MongoDB hingga 1.000.000 rekaman. Pada studi tersebut, RavenDB mencatat performa tinggi untuk "
        "bulk ingestion dan operasi baca/tulis berbasis kunci. Pola yang sama muncul pada pengujian 100.000 dokumen "
        "kami: RavenDB mencapai rata-rata bulk insert 16.908,38 ops/s dan read by key 2,44 ms. "
        "Qaddara et al. (2025) juga menunjukkan pada simulasi pemrosesan paralel bahwa arsitektur mesin penyimpanan "
        "menentukan stabilitas throughput antar-operasi."
    )
    add_body(
        doc,
        "Pada sisi Firebase Firestore, Kesavan et al. (2023) menjelaskan bahwa arsitektur Firestore di atas Google Spanner "
        "membuat latensi query bergantung pada ukuran hasil (result set), bukan ukuran total koleksi, karena seluruh "
        "query memakai indeks terdistribusi (Google, 2026b). Hasil pengujian lokal kami menunjukkan kontras yang jelas: "
        "query_filter_agg pada Firestore Emulator membutuhkan rata-rata 4.312,67 ms (4,31 detik), jauh lebih lambat "
        "dibanding RavenDB (17,26 ms). Perbedaan ini terjadi karena Firestore Emulator berbasis Java di memori lokal "
        "tidak mereplikasi mesin indeks terdistribusi Spanner di produksi."
    )
    add_body(
        doc,
        "Sementara itu, studi Carvalho et al. (2023) dan Ferreira et al. (2025) mencatat adanya trade-off antara "
        "jaminan konsistensi kuat dan latensi operasi pada basis data NoSQL dokumen. Pada eksperimen kami, trade-off "
        "tersebut terlihat pada operasi update: Firestore Emulator mencatat 3,83 ms (unggul atas RavenDB sebesar 6,11 ms), "
        "sedangkan RavenDB unggul pada bulk insert (16.908,38 vs 1.904,28 ops/s), read by key (2,44 vs 4,01 ms), "
        "dan query analitik terindeks (17,26 vs 4.312,67 ms)."
    )

    # BAB 5
    doc.add_heading("5. Analisis Kebutuhan AI dan Studi Kasus", level=1)
    doc.add_heading("5.1 Pemetaan 5 Kebutuhan Pipeline AI", level=2)
    add_styled_table(
        doc,
        ["Kebutuhan AI", "Analisis Kecocokan RavenDB", "Analisis Kecocokan Firebase Firestore"],
        [
            ["1. Penyimpanan data latih & metadata", "Sangat cocok: JSON fleksibel + Attachments biner + Revisions untuk versi dataset.", "Cocok untuk label & metadata dataset (dokumen fleksibel); data mentah besar perlu disimpan di object storage karena batas 1 MiB/dokumen."],
            ["2. Vector search dan RAG", "Cocok pada v7.0+ (mendukung indeks vektor HNSW native), meski vector DB khusus tetap unggul di skala masif.", "Cukup cocok: KNN find_nearest dengan indeks vektor + LangChain FirestoreVectorStore; untuk skala besar vector DB khusus lebih unggul (tidak diuji di emulator)."],
            ["3. Feature store & inferensi real-time", "Cukup cocok: read by key ~2,44 ms + aggressive client caching, namun di bawah in-memory Redis.", "Cukup cocok: read by key ~4,01 ms di emulator; di produksi ditambah latensi jaringan dan biaya per baca."],
            ["4. Knowledge graph", "Cukup cocok untuk relasi ringan via fitur include() dalam 1 round-trip tanpa JOIN.", "Kurang cocok: tanpa JOIN/traversal graf; relasi hanya lewat referensi/subkoleksi dengan banyak query."],
            ["5. Logging, monitoring, & memori agen", "Sangat cocok: memiliki tipe Time Series bawaan dan Document Expiration (TTL).", "Sangat cocok untuk riwayat chat & memori agen (FirestoreChatMessageHistory, listener real-time); log volume besar perlu memperhitungkan biaya per tulis."],
        ],
        col_widths_cm=[3.5, 6.2, 6.1],
    )
    add_body(
        doc,
        "Sumber kolom RavenDB: Ciumac et al. (2026), Hibernating Rhinos (2026a; 2026b; 2026f), dan hasil eksperimen "
        "pada Bagian 4.5. Sumber kolom Firebase Firestore: Google (2026a; 2026d; 2026e; 2026f), Kesavan et al. (2023), "
        "dan hasil eksperimen pada Bagian 4.6."
    )

    doc.add_heading("5.2 Studi Kasus: Chatbot Layanan Akademik IT Del Berbasis RAG", level=2)
    add_body(
        doc,
        "Untuk membangun Chatbot Layanan Akademik IT Del berbasis Retrieval-Augmented Generation (RAG), kelompok ini "
        "merancang arsitektur hibrida yang membagi peran antara RavenDB dan Firebase Firestore sesuai keunggulan "
        "masing-masing berdasarkan hasil benchmark."
    )
    add_body(
        doc,
        "1. RavenDB sebagai Knowledge Base dan Mesin Pencarian Vektor RAG: Seluruh dokumen akademik (peraturan akademik, "
        "kurikulum, silabus, jadwal, dan berkas PDF lampiran) disimpan di RavenDB memanfaatkan fitur Attachments dan "
        "Revisions untuk melacak versi dokumen (Hibernating Rhinos, 2026a). Indeks vektor HNSW pada RavenDB 7.x "
        "(Hibernating Rhinos, 2026f) menangani pencarian kemiripan semantik antar-potongan teks (chunks). Pemilihan "
        "RavenDB untuk lapisan ini didasari hasil benchmark: bulk insert mencapai 16.908,38 ops/s (~8,9 kali lebih cepat "
        "dari Firestore Emulator) sehingga pembaruan korpus ribuan dokumen tiap awal semester berlangsung cepat, "
        "sedangkan query filter dan agregasi hanya memakan 17,26 ms."
    )
    add_body(
        doc,
        "2. Firebase Firestore sebagai Lapisan State Real-Time dan Memori Percakapan: Riwayat percakapan mahasiswa, "
        "konteks sesi agen (melalui integrasi FirestoreChatMessageHistory pada LangChain), serta data umpan balik "
        "pengguna disimpan di Firestore (Google, 2026f). Layanan ini cocok untuk sisi klien web dan mobile karena "
        "menyediakan sinkronisasi real-time tanpa pengelolaan server serta latensi baca dan ubah per kunci yang rendah "
        "dan stabil (read_by_key 4,01 ms dan update 3,83 ms pada hasil benchmark)."
    )
    add_body(
        doc,
        "3. Alasan Teknis Kombinasi: Memisahkan korpus pengetahuan ke RavenDB mencegah pembengkakan biaya baca/tulis "
        "Firestore saat pemindaian dokumen sekaligus menghindari batas ukuran 1 MiB per dokumen di Firestore (Google, 2026a). "
        "Sebaliknya, menempatkan sesi chat di Firestore menjaga respons antarmuka mahasiswa tetap real-time tanpa "
        "membebani klaster basis pengetahuan."
    )

    # BAB 6
    doc.add_heading("6. Kesimpulan dan Kendala yang Dihadapi", level=1)
    add_body(
        doc,
        "Kesimpulan: Pengujian 100.000 dokumen AI dalam 3 kali pengulangan menunjukkan karakteristik performa yang "
        "berbeda antara RavenDB dan Firebase Firestore Emulator. RavenDB unggul pada bulk insert (16.908,38 ± 7.686,87 "
        "ops/s berbanding 1.904,28 ± 184,45 ops/s), read_by_key (2,44 ms berbanding 4,01 ms), dan query_filter_agg "
        "(17,26 ms berbanding 4.312,67 ms), dengan konsumsi memori container lebih rendah (~450 MB berbanding 1,296 GiB). "
        "Sebaliknya, Firestore Emulator unggul pada operasi update per dokumen (3,83 ms berbanding 6,11 ms) dan "
        "menawarkan kemudahan arsitektur serverless serta real-time listener untuk aplikasi web maupun mobile."
    )
    add_body(
        doc,
        "Kendala yang Dihadapi: Pertama, pengujian berjalan pada dua laptop dengan spesifikasi CPU dan batas memori VM "
        "berbeda (Ryzen 5 7535HS dengan limit VM 1,916 GiB untuk RavenDB vs Core i3-1215U dengan limit VM WSL2 3,611 GiB "
        "untuk Firestore), sehingga perbandingan perangkat keras tidak sepenuhnya simetris. Kedua, Firestore diuji "
        "menggunakan emulator lokal berbasis JVM di memori tanpa latensi jaringan cloud dan tanpa mesin indeks Spanner "
        "asli, yang menyebabkan query_filter_agg melambat hingga 4,31 detik. Ketiga, RavenDB mengalami efek cold-start "
        "pada Run 1 bulk insert (8.078 ops/s dibanding 20.542–22.104 ops/s pada Run 2–3) saat memanaskan page cache "
        "Voron. Keempat, metrik penyimpanan kedua sistem tidak setara langsung karena SizeOnDisk RavenDB (400,12 MB) "
        "mencakup dokumen beserta dua auto-index, sedangkan Firestore (65,77 MB) hanya berupa estimasi ukuran dokumen."
    )

    # BAB 7
    doc.add_heading("7. Kontribusi Anggota dan Pernyataan Penggunaan AI Generatif", level=1)
    add_body(doc, "Josua Sianturi (12S24035): Melakukan kajian literatur RavenDB (Dimensi 1–7), menyiapkan lingkungan Docker, membuat generator dataset 100.000 record dan skrip benchmark RavenDB, serta mengolah hasil eksperimen.", bold_prefix="Kontribusi Anggota 1 — ")
    add_body(doc, "Swasti Maristella Sihombing (12S24030): Menyiapkan Firebase Firestore Emulator di Docker, membuat skrip "
             "benchmark Firestore dan grafik perbandingan, menjalankan eksperimen Firestore (100.000 dokumen, 3 run) "
             "beserta dokumentasinya, serta melakukan kajian literatur Firestore (Dimensi 1–7), analisis hasil eksperimen, "
             "studi kasus, dan penyusunan akhir laporan serta paper JICSA.", bold_prefix="Kontribusi Anggota 2 — ")
    add_body(
        doc,
        "Kelompok ini menggunakan bantuan AI generatif (Antigravity / Gemini dan Claude dari Anthropic) untuk "
        "membantu memahami konsep arsitektur RavenDB dan Firebase Firestore, menyiapkan konfigurasi Firestore "
        "Emulator di Docker, menyusun dan melakukan debugging skrip Python benchmark serta visualisasi grafik, "
        "dan merapikan struktur kerangka dokumen. Seluruh hasil eksperimen benchmark dijalankan secara nyata "
        "di lingkungan Docker lokal, seluruh angka pada tabel diverifikasi langsung dari keluaran CSV dan log "
        "terminal, serta narasi akhir disunting dan diperiksa kebenarannya oleh anggota kelompok.",
        bold_prefix="Pernyataan Penggunaan AI Generatif: ",
    )

    # DAFTAR PUSTAKA & LAMPIRAN
    doc.add_heading("Daftar Pustaka", level=1)
    firestore_refs = [[('Carvalho, I., Sá, F., & Bernardino, J. (2023). Performance evaluation of NoSQL document databases: Couchbase, CouchDB, and MongoDB. ', False), ('Algorithms, 16', True), ('(2), 78. https://doi.org/10.3390/a16020078', False)], [('da Silva, L. F., & Lima, J. V. F. (2023). An evaluation of relational and NoSQL distributed databases on a low-power cluster. ', False), ('The Journal of Supercomputing, 79', True), ('(12), 13402–13420. https://doi.org/10.1007/s11227-023-05166-7', False)], [('Google. (2026a). ', False), ('Cloud Firestore data model', True), ('. Firebase Documentation. https://firebase.google.com/docs/firestore/data-model', False)], [('Google. (2026b). ', False), ('Index overview', True), ('. Firebase Documentation. https://firebase.google.com/docs/firestore/query-data/index-overview', False)], [('Google. (2026c). ', False), ('Transaction serializability and isolation', True), ('. Firebase Documentation. https://firebase.google.com/docs/firestore/transaction-data-contention', False)], [('Google. (2026d). ', False), ('Usage and limits', True), ('. Firebase Documentation. https://firebase.google.com/docs/firestore/quotas', False)], [('Google. (2026e). ', False), ('Search with vector embeddings', True), ('. Firebase Documentation. https://firebase.google.com/docs/firestore/vector-search', False)], [('Google. (2026f). ', False), ('Build LLM-powered applications using LangChain', True), ('. Google Cloud Documentation. https://docs.cloud.google.com/firestore/native/docs/langchain', False)], [('Google. (2026g). ', False), ('Firestore service level agreement (SLA)', True), ('. Google Cloud. https://cloud.google.com/firestore/sla', False)], [('Győrödi, C. A., Dumşe-Burescu, D. V., Zmaranda, D. R., & Győrödi, R. Ş. (2022). A comparative study of MongoDB and document-based MySQL for big data application data management. ', False), ('Big Data and Cognitive Computing, 6', True), ('(2), 49. https://doi.org/10.3390/bdcc6020049', False)], [('Inupakutika, D., Rodriguez, G., Akopian, D., Lama, P., Chalela, P., & Ramirez, A. G. (2022). On the performance of cloud-based mHealth applications: A methodology on measuring service response time and a case study. ', False), ('IEEE Access, 10', True), (', 53208–53224. https://doi.org/10.1109/ACCESS.2022.3174855', False)], [('Kesavan, R., Gay, D., Thevessen, D., Shah, J., & Mohan, C. (2023). Firestore: The NoSQL serverless database for the application developer. In ', False), ('2023 IEEE 39th International Conference on Data Engineering (ICDE)', True), (' (pp. 3367–3379). IEEE. https://research.google/pubs/firestore-the-nosql-serverless-database-for-the-application-developer/', False)], [('Kim, S., Hoang, Y., Yu, T. T., & Kanwar, Y. S. (2023). GeoYCSB: A benchmark framework for the performance and scalability evaluation of geospatial NoSQL databases. ', False), ('Big Data Research, 31', True), (', 100368. https://doi.org/10.1016/j.bdr.2023.100368', False)], [('Kot, S., & Smołka, J. (2023). A performance analysis of a cloud database on mobile devices. ', False), ('Journal of Computer Sciences Institute, 29', True), (', 360–365. https://doi.org/10.35784/jcsi.3798', False)], [('Pan, J. J., Wang, J., & Li, G. (2024). Survey of vector database management systems. ', False), ('The VLDB Journal, 33', True), (', 1591–1615. https://doi.org/10.1007/s00778-024-00864-x', False)], [('Peng, B., Zhu, Y., Liu, Y., Bo, X., Shi, H., Hong, C., Zhang, Y., & Tang, S. (2026). Graph retrieval-augmented generation: A survey. ', False), ('ACM Transactions on Information Systems, 44', True), ('(2), 1–52. https://doi.org/10.1145/3777378', False)], [('Semma, A. B., Ali, M., Saerozi, M., Mansur, M., & Kusrini, K. (2023). Cloud computing: Google Firebase Firestore optimization analysis. ', False), ('Indonesian Journal of Electrical Engineering and Computer Science, 29', True), ('(3), 1719–1728. https://doi.org/10.11591/ijeecs.v29.i3.pp1719-1728', False)], [('Shafiei, H., Khonsari, A., & Mousavi, P. (2022). Serverless computing: A survey of opportunities, challenges, and applications. ', False), ('ACM Computing Surveys, 54', True), ('(11s), 1–32. https://doi.org/10.1145/3510611', False)]]
    firestore_refs += [[('Aguilar Vera, R., Naal Jácome, A., Díaz Mendoza, J., & Gómez Gómez, O. (2023). NoSQL database modeling and management: A systematic literature review. ', False), ('Revista Facultad de Ingeniería, 32', True), ('(65), e16519. https://doi.org/10.19053/01211129.v32.n65.2023.16519', False)], [('Ali, A., Naeem, S., Anam, S., & Ahmed, M. (2023). A state of art survey for big data processing and NoSQL database architecture. ', False), ('International Journal of Computing and Digital Systems, 14', True), ('(1), 297–309. https://doi.org/10.12785/ijcds/140124', False)], [('Ferreira, S., Mendonça, J., Nogueira, B., Tiengo, W., & Andrade, E. (2025). Benchmarking consistency levels of cloud-distributed NoSQL databases using YCSB. ', False), ('IEEE Access, 13', True), (', 63428–63438. https://doi.org/10.1109/ACCESS.2025.3558923', False)], [('Hamaji, K., & Nakamoto, Y. (2024). A MongoDB document reconstruction support system using natural language processing. ', False), ('Software, 3', True), ('(2), 206–225. https://doi.org/10.3390/software3020010', False)], [('Khan, W., Kumar, T., Zhang, C., Raj, K., Roy, A. M., & Luo, B. (2023). SQL and NoSQL database software architecture performance analysis and assessments—A systematic literature review. ', False), ('Big Data and Cognitive Computing, 7', True), ('(2), 97. https://doi.org/10.3390/bdcc7020097', False)], [('Kpekpassi, D., & Faye, D. (2025). NoSQL databases: A survey. ', False), ('African Journal of Research in Computer Science and Applied Mathematics, 43', True), ('. https://doi.org/10.46298/arima.13970', False)], [('Zmaranda, D. R., Moisi, C. I., Győrödi, C. A., Győrödi, R. Ş., & Bandici, L. (2021). An analysis of the performance and configuration features of MySQL document store and Elasticsearch as an alternative backend in a data replication solution. ', False), ('Applied Sciences, 11', True), ('(24), 11590. https://doi.org/10.3390/app112411590', False)]]
    firestore_refs += [
        [('Ciumac, M., Győrödi, C. A., Győrödi, R. Ș., & Costea, F. M. (2026). Performance evaluation of MongoDB and RavenDB in IIoT-inspired data-intensive mobile and web applications. ', False), ('Future Internet, 18', True), ('(1), 57. https://doi.org/10.3390/fi18010057', False)],
        [('Hibernating Rhinos. (2026a). ', False), ('Revisions overview', True), ('. RavenDB 7.0 Documentation. https://ravendb.net/docs/article-page/7.0/csharp/document-extensions/revisions/overview', False)],
        [('Hibernating Rhinos. (2026b). ', False), ('Storage engine (Voron)', True), ('. RavenDB 7.0 Documentation. https://ravendb.net/docs/article-page/7.0/csharp/server/storage/storage-engine', False)],
        [('Hibernating Rhinos. (2026c). ', False), ('What is RQL', True), ('. RavenDB 7.0 Documentation. https://ravendb.net/docs/article-page/7.0/csharp/client-api/session/querying/what-is-rql', False)],
        [('Hibernating Rhinos. (2026d). ', False), ('Creating and deploying indexes', True), ('. RavenDB 7.0 Documentation. https://ravendb.net/docs/article-page/7.0/csharp/indexes/creating-and-deploying', False)],
        [('Hibernating Rhinos. (2026e). ', False), ('Sharding overview', True), ('. RavenDB 7.0 Documentation. https://ravendb.net/docs/article-page/7.0/csharp/sharding/overview', False)],
        [('Hibernating Rhinos. (2026f). ', False), ('RavenDB as a vector database', True), ('. RavenDB 7.0 Documentation. https://ravendb.net/docs/article-page/7.0/csharp/ai-integration/vector-search/ravendb-as-vector-database', False)],
        [('Qaddara, I., Alraba’nah, Y., & Hiari, M. O. (2025). Evaluation of SQL and NoSQL databases on parallel processing. ', False), ('Engineering, Technology & Applied Science Research, 15', True), ('(4), 24298–24304. https://doi.org/10.48084/etasr.10620', False)],
    ]
    firestore_refs.sort(key=lambda ref: ref[0][0].lower())  # APA: urut alfabetis penulis
    for ref in firestore_refs:
        add_reference(doc, ref)

    doc.add_heading("Lampiran: Tautan Repositori GitHub", level=1)
    add_body(doc, "https://github.com/josuaaasianturiii/bdl-kelompok5-nosql-benchmark",
             bold_prefix="Tautan Repositori GitHub Kelompok 5: ")

    out_path = root_dir / "BDL_Kelompok5_Laporan.docx"
    doc.save(out_path)
    print(f"Saved report -> {out_path}")


if __name__ == "__main__":
    main()
