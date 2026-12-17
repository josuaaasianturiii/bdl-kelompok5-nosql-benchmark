"""Build Deliverable 2: BDL_Kelompok5_PaperJICSA.docx following the JICSA template structure.

Populates Title, Authors, Affiliations, Methods, RavenDB Results (with 300 DPI chart),
and Acknowledgments (including AI disclosure), while providing clear structured sections
for Related Work, Firestore Results, Discussion, Conclusion, and APA References.
"""

import csv
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


def set_horizontal_table_borders(table) -> None:
    """Apply JICSA-style horizontal-only borders (top, header-bottom, table-bottom)."""
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "bottom", "insideH"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "6")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    for edge in ("left", "right", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    tbl_pr.append(borders)


def configure_jicsa_document(doc: Document) -> None:
    """Configure JICSA trim size (210 x 280 mm), 12 pt Times New Roman, single spacing."""
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(28.0)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    normal.paragraph_format.line_spacing = 1.0
    normal.paragraph_format.space_after = Pt(6)

    for level in (1, 2):
        h = doc.styles[f"Heading {level}"]
        h.font.name = "Times New Roman"
        h.font.bold = True
        h.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
        h.font.size = Pt(12 if level == 1 else 11)
        h.paragraph_format.space_before = Pt(10)
        h.paragraph_format.space_after = Pt(4)
        h.paragraph_format.line_spacing = 1.0


def add_p(doc: Document, text: str, justify: bool = True, italic: bool = False, color: RGBColor | None = None) -> None:
    """Add a standard JICSA body paragraph."""
    p = doc.add_paragraph()
    if justify:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(text)
    r.italic = italic
    if color:
        r.font.color.rgb = color


def add_placeholder(doc: Document, text: str) -> None:
    """Add a red italic placeholder for sections to be completed/paraphrased by authors."""
    add_p(doc, text, justify=False, italic=True, color=RGBColor(0x9B, 0x2C, 0x2C))


def add_jicsa_table(doc: Document, caption: str, headers: list[str], rows: list[list[str]]) -> None:
    """Add a JICSA-formatted table with caption above and horizontal rules only."""
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    r_cap = p_cap.add_run(caption)
    r_cap.bold = True
    r_cap.font.size = Pt(10.5)

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_horizontal_table_borders(table)

    for idx, h in enumerate(headers):
        cell = table.rows[0].cells[idx]
        cell.text = h
        for p in cell.paragraphs:
            p.paragraph_format.space_after = Pt(2)
            for run in p.runs:
                run.bold = True
                run.font.name = "Times New Roman"
                run.font.size = Pt(10)

    for r_idx, row_data in enumerate(rows):
        for c_idx, val in enumerate(row_data):
            cell = table.rows[r_idx + 1].cells[c_idx]
            cell.text = val
            for p in cell.paragraphs:
                p.paragraph_format.space_after = Pt(2)
                for run in p.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(10)

    doc.add_paragraph()


def add_reference(doc: Document, parts: list[tuple[str, bool]]) -> None:
    """One APA reference entry with italic parts and a 1.27 cm hanging indent."""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.27)
    p.paragraph_format.first_line_indent = Cm(-1.27)
    for text, italic in parts:
        run = p.add_run(text)
        run.italic = italic
        run.font.size = Pt(11)


def add_figure(doc: Document, path: Path, caption: str, width_in: float = 5.8) -> None:
    """Insert a figure from results/ (fails loudly if missing) with its caption below."""
    if not path.exists():
        raise FileNotFoundError(f"Figure not found: {path}")
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.add_run().add_picture(str(path), width=Inches(width_in))
    p_cap = doc.add_paragraph(caption)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER


def read_summary(path: Path) -> list[dict[str, str]]:
    """Load summary CSV rows."""
    with path.open("r", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def main() -> None:
    root_dir = Path(__file__).resolve().parent.parent
    summary_rows = read_summary(root_dir / "results" / "ravendb_summary.csv")
    chart_path = root_dir / "results" / "ravendb_benchmark_chart.png"
    results_dir = root_dir / "results"
    fs_rows = read_summary(results_dir / "firestore_summary.csv")
    fs_storage = read_summary(results_dir / "firestore_storage_stats.csv")
    fs = {r["operation"]: r for r in fs_rows}

    def num(value: str, digits: int = 2) -> str:
        return f"{float(value):,.{digits}f}"

    doc = Document()
    configure_jicsa_document(doc)

    # Title & Authors
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_after = Pt(6)
    r_title = p_title.add_run(
        "Comparative Architectural and Performance Analysis of RavenDB and Firebase Firestore for Artificial Intelligence Pipelines"
    )
    r_title.bold = True
    r_title.font.size = Pt(15)

    p_auth = doc.add_paragraph()
    p_auth.add_run("Josua Sianturi").bold = True
    p_auth.add_run("1*, ")
    p_auth.add_run("Swasti Maristella Sihombing").bold = True
    p_auth.add_run("1")

    add_p(
        doc,
        "1 Faculty of Informatics and Electrical Engineering, Institut Teknologi Del, Sitoluama, Laguboti, Toba, 22381, INDONESIA\n"
        "*Corresponding Author: [isi_email_josua@students.del.ac.id]",
        justify=False,
    )

    # Abstract & Keywords
    doc.add_heading("Abstract", level=1)
    add_placeholder(
        doc,
        "[Max 300 words — finalize after Firebase Firestore results are complete. Cover: (1) background on NoSQL for AI pipelines, "
        "(2) objective comparing RavenDB and Firebase Firestore across 8 dimensions, (3) methods (100k AI dataset, 3 runs), "
        "(4) key RavenDB vs Firestore findings, and (5) main conclusion/recommendation.]"
    )
    add_p(doc, "Keywords: NoSQL, Document Database, RavenDB, Firebase Firestore, AI Pipeline, Benchmark", justify=False)

    # 1. Introduction
    doc.add_heading("1. Introduction", level=1)
    add_p(
        doc,
        "Modern artificial intelligence (AI) applications process heterogeneous data types ranging from semi-structured "
        "training corpora and metadata to real-time inference features, agent conversation memory, and dense vector embeddings "
        "for Retrieval-Augmented Generation (RAG). Conventional relational database management systems often face schema rigidity "
        "and horizontal scaling bottlenecks under these workloads, motivating the adoption of document-oriented NoSQL databases."
    )
    add_placeholder(
        doc,
        "[Expand Introduction with 3–5 paragraphs: problem statement comparing self-hosted/ACID-centric document engines (RavenDB) "
        "versus serverless cloud-managed document stores (Firebase Firestore), research questions, and paper contributions. "
        "Paraphrase all sentences to keep Turnitin Similarity < 15% and AI Detection < 25%.]"
    )

    # 2. Related Work
    doc.add_heading("2. Related Work", level=1)
    add_placeholder(
        doc,
        "[Synthesize >20 peer-reviewed references (at least 80% journal articles from 2021–2026 with DOI/URL, managed via Zotero/Mendeley). "
        "Group into themes: (2.1) NoSQL Document Database Architectures & Storage Engines (B+Tree/Voron vs LSM-Tree), "
        "(2.2) Consistency Models, CAP Trade-offs, and ACID in Distributed NoSQL, and "
        "(2.3) Empirical Benchmarks of NoSQL Systems for AI/RAG Workloads. Avoid summarizing papers one by one; synthesize findings across studies.]"
    )

    # 3. Methods
    doc.add_heading("3. Methods", level=1)
    doc.add_heading("3.1 Experimental Environment and Systems Under Test", level=2)
    add_p(
        doc,
        "To evaluate RavenDB under controlled, reproducible conditions, RavenDB Community Edition (v7.2.11, AGPL license) "
        "was deployed using Docker Compose (container limit: 2.0 CPU cores) on a Windows 11 host equipped with an AMD Ryzen 5 7535HS "
        "processor (6 cores, 12 threads) and 8 GB RAM (7.21 GB usable; WSL2 Docker VM limit 1.916 GiB). "
        "All benchmark workloads were executed from Python 3.14.7 using persistent HTTP sessions (requests.Session)."
    )
    add_p(
        doc,
        "Firebase Firestore was evaluated through the Firebase Local Emulator Suite (Firebase CLI 14 with a Java 21 runtime), "
        "packaged as a custom Docker image and deployed with the same Docker Compose resource limits as RavenDB (2.0 CPU cores, "
        "4 GB memory). The host was a Windows 11 laptop (Lenovo IdeaPad Flex 5 14IAU7) with a 12th-generation Intel Core i3-1215U "
        "processor (6 cores, 8 threads) and 8 GB RAM (7.57 GB usable; effective container limit 3.611 GiB imposed by the WSL2 VM). "
        "Workloads were issued from Python 3.14.4 with the official google-cloud-firestore client library. Because the two systems "
        "were measured on different hosts and the emulator runs locally without network latency or Firestore's distributed "
        "Spanner-based backend, the Firestore figures characterize the emulator rather than the production service."
    )

    doc.add_heading("3.2 Dataset Design and Workload Scenarios", level=2)
    add_p(
        doc,
        "A deterministic synthetic AI dataset of 100,000 JSONL records (66.60 MB raw size, random seed = 42) was generated. "
        "Each document contains a unique identifier, title, text content, category (6 classes), source, token count, relevance score, "
        "verification flag, tags, timestamp, and a 16-dimensional embedding vector. Four core operations were benchmarked across 3 repeated runs: "
        "(1) Bulk Insert of 100,000 documents (batch size = 1,000); (2) Read by Key (1,000 random lookups); "
        "(3) Filtered and Aggregation Queries in RQL (200 queries after index warm-up); and (4) Single-Document PATCH Updates (1,000 random updates)."
    )
    add_p(
        doc,
        "The Firestore workload reused the same dataset, random seed, operation counts, and CSV format, with all documents deleted "
        "through the emulator endpoint before every run. Three adaptations follow from Firestore's design: bulk insert used "
        "WriteBatch commits of 500 documents; the per-category aggregation was expressed as six count() queries because Firestore "
        "offers no GROUP BY; and, since the emulator exposes no disk statistics, storage was estimated with Firestore's documented "
        "document-size formula (excluding indexes) while memory was read from docker stats."
    )

    # 4. Results
    doc.add_heading("4. Results", level=1)
    doc.add_heading("4.1 Eight-Dimension Architectural Comparison", level=2)
    add_jicsa_table(
        doc,
        "Table 1. Architectural Comparison of RavenDB and Firebase Firestore",
        ["Dimension", "RavenDB (v7.2.11)", "Firebase Firestore"],
        [
            ["Purpose & Origin", "Hibernating Rhinos (2010), .NET; ACID document store", "Google; successor of Datastore, launched 2019; serverless app database"],
            ["Data Model", "JSON documents + Attachments, Time Series, Counters, Revisions", "Schemaless documents grouped in collections and subcollections"],
            ["Storage & Architecture", "Voron (memory-mapped B+Tree, CoW, WAL), Corax/Lucene, Raft", "Built on Spanner (documents and index entries as rows); multi-tenant"],
            ["Query Language & API", "RQL (SQL-like), Auto-Indexing, Map-Reduce, REST/SDK", "SDK/REST/gRPC queries; automatic + composite indexes; count/sum/avg; no JOIN"],
            ["Consistency & ACID", "Full ACID on documents/cluster; eventual indexing (tunable)", "Strongly consistent reads; serializable ACID transactions"],
            ["Scalability", "Vertical (OS page cache) & horizontal (sharding v6+, replicas)", "Automatic horizontal scaling; 99.99% regional / 99.999% multi-region SLA"],
            ["Ecosystem & AI", "AGPLv3 Docker/Cloud, native Vector Search (HNSW v7+)", "Proprietary managed service; KNN vector search"],
        ],
    )

    doc.add_heading("4.2 Benchmark Performance Results", level=2)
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
    add_jicsa_table(
        doc,
        "Table 2. RavenDB Benchmark Summary Across Three Independent Runs (Mean ± SD)",
        ["Operation", "Total Time (s)", "Throughput (ops/s)", "Avg (ms)", "p95 (ms)", "p99 (ms)"],
        summary_table_rows,
    )
    add_p(
        doc,
        "RavenDB achieved an average bulk-insert throughput of 16,908.38 ± 7,686.87 ops/s (total 7.26 ± 4.44 s for 100,000 records), "
        "point-lookup (read by key) latency of 2.44 ± 0.39 ms (417.09 ops/s), filtered/aggregation query latency of 17.26 ± 0.88 ms "
        "(58.05 ops/s), and single-document PATCH update latency of 6.11 ± 1.41 ms (169.03 ops/s). "
        "Total database storage on disk reached 400.12 MB (including two auto-generated indexes), while container memory usage "
        "was 749 MiB (38.17% of the 1.916 GiB Docker VM limit) and RavenDB internal process memory stabilized around 978.35 MB."
    )

    if chart_path.exists():
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.add_run().add_picture(str(chart_path), width=Inches(5.8))
        p_cap = doc.add_paragraph("Fig. 1. RavenDB throughput and latency (Mean ± SD across 3 runs)")
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    add_jicsa_table(
        doc,
        "Table 3. Firebase Firestore (Emulator) Benchmark Summary Across Three Independent Runs (Mean ± SD)",
        ["Operation", "Total Time (s)", "Throughput (ops/s)", "Avg (ms)", "p95 (ms)", "p99 (ms)"],
        [
            [r["operation"],
             f"{r['total_time_s_mean']} ± {r['total_time_s_std']}",
             f"{r['throughput_ops_s_mean']} ± {r['throughput_ops_s_std']}",
             f"{r['avg_latency_ms_mean']} ± {r['avg_latency_ms_std']}",
             f"{r['p95_latency_ms_mean']} ± {r['p95_latency_ms_std']}",
             f"{r['p99_latency_ms_mean']} ± {r['p99_latency_ms_std']}"]
            for r in fs_rows
        ],
    )
    add_p(
        doc,
        f"Firebase Firestore (emulator) reached a bulk-insert throughput of {num(fs['bulk_insert']['throughput_ops_s_mean'])} ± "
        f"{num(fs['bulk_insert']['throughput_ops_s_std'])} documents/s, a read-by-key latency of "
        f"{num(fs['read_by_key']['avg_latency_ms_mean'])} ± {num(fs['read_by_key']['avg_latency_ms_std'])} ms, a filtered/aggregation "
        f"query latency of {num(fs['query_filter_agg']['avg_latency_ms_mean'])} ± {num(fs['query_filter_agg']['avg_latency_ms_std'])} ms, "
        f"and an update latency of {num(fs['update']['avg_latency_ms_mean'])} ± {num(fs['update']['avg_latency_ms_std'])} ms. "
        f"The estimated document storage was {num(fs_storage[-1]['estimated_doc_storage_mb'])} MB for 100,000 documents, and "
        f"container memory reached {fs_storage[-1]['container_mem_usage']} after the third run."
    )
    add_figure(doc, results_dir / "firestore_benchmark_chart.png",
               "Fig. 2. Firebase Firestore (emulator) throughput and latency (Mean ± SD across 3 runs, log scale)")
    add_figure(doc, results_dir / "comparison_benchmark_chart.png",
               "Fig. 3. RavenDB versus Firebase Firestore (Mean ± SD across 3 runs, log scale)", width_in=6.0)

    # 5. Discussion
    doc.add_heading("5. Discussion", level=1)
    add_placeholder(
        doc,
        "[Discuss: (5.1) Why RavenDB exhibited cold-start variance on Run 1 bulk insert (8,078 vs 20,542–22,104 ops/s on Runs 2–3) "
        "due to Voron memory-mapped page warm-up and disk pre-allocation overhead (66.60 MB -> 400.12 MB); "
        "(5.2) Direct comparison with Firebase Firestore and prior literature benchmarks; "
        "(5.3) Mapping both databases to 5 AI pipeline requirements (training metadata, RAG/vector search, feature store, knowledge graph, agent memory) "
        "+ Case Study: IT Del Academic RAG Chatbot.]"
    )

    # 6. Conclusion
    doc.add_heading("6. Conclusion", level=1)
    add_placeholder(
        doc,
        "[Summarize key quantitative and architectural takeaways, best-fit AI scenarios for RavenDB vs Firebase Firestore, and future work.]"
    )

    # Acknowledgments, Conflict of Interest, Author Contribution
    doc.add_heading("Acknowledgments", level=1)
    add_p(
        doc,
        "The authors thank the Faculty of Informatics and Electrical Engineering (FITE), Institut Teknologi Del, for supporting the "
        "12S3102 Advanced Database course project. Generative AI tools (Antigravity / Gemini and Anthropic's Claude) were used to assist in understanding "
        "database architecture concepts, configuring the Firestore Emulator in Docker, writing and debugging Python benchmark and "
        "plotting scripts, and structuring the manuscript outline. "
        "All benchmark experiments were executed directly by the authors, and all reported metrics and literature citations were "
        "independently verified."
    )

    doc.add_heading("Conflict of Interest", level=1)
    add_p(doc, "Authors declare that there is no conflict of interest regarding the publication of this paper.")

    doc.add_heading("Author Contribution", level=1)
    add_p(
        doc,
        "The authors confirm contribution to the paper as follows: study conception and design: Josua Sianturi, Swasti Maristella Sihombing; "
        "data collection and RavenDB benchmarking: Josua Sianturi; Firebase Firestore benchmarking: Swasti Maristella Sihombing; "
        "analysis and interpretation of results: Josua Sianturi, Swasti Maristella Sihombing; draft manuscript preparation: Josua Sianturi, Swasti Maristella Sihombing. "
        "All authors reviewed the results and approved the final version of the manuscript."
    )

    # References
    doc.add_heading("References", level=1)
    firestore_refs = [[('Carvalho, I., Sá, F., & Bernardino, J. (2023). Performance evaluation of NoSQL document databases: Couchbase, CouchDB, and MongoDB. ', False), ('Algorithms, 16', True), ('(2), 78. https://doi.org/10.3390/a16020078', False)], [('da Silva, L. F., & Lima, J. V. F. (2023). An evaluation of relational and NoSQL distributed databases on a low-power cluster. ', False), ('The Journal of Supercomputing, 79', True), ('(12), 13402–13420. https://doi.org/10.1007/s11227-023-05166-7', False)], [('Google. (2026a). ', False), ('Cloud Firestore data model', True), ('. Firebase Documentation. https://firebase.google.com/docs/firestore/data-model', False)], [('Google. (2026b). ', False), ('Transaction serializability and isolation', True), ('. Firebase Documentation. https://firebase.google.com/docs/firestore/transaction-data-contention', False)], [('Google. (2026c). ', False), ('Search with vector embeddings', True), ('. Firebase Documentation. https://firebase.google.com/docs/firestore/vector-search', False)], [('Győrödi, C. A., Dumşe-Burescu, D. V., Zmaranda, D. R., & Győrödi, R. Ş. (2022). A comparative study of MongoDB and document-based MySQL for big data application data management. ', False), ('Big Data and Cognitive Computing, 6', True), ('(2), 49. https://doi.org/10.3390/bdcc6020049', False)], [('Inupakutika, D., Rodriguez, G., Akopian, D., Lama, P., Chalela, P., & Ramirez, A. G. (2022). On the performance of cloud-based mHealth applications: A methodology on measuring service response time and a case study. ', False), ('IEEE Access, 10', True), (', 53208–53224. https://doi.org/10.1109/ACCESS.2022.3174855', False)], [('Kesavan, R., Gay, D., Thevessen, D., Shah, J., & Mohan, C. (2023). Firestore: The NoSQL serverless database for the application developer. In ', False), ('2023 IEEE 39th International Conference on Data Engineering (ICDE)', True), (' (pp. 3367–3379). IEEE. https://research.google/pubs/firestore-the-nosql-serverless-database-for-the-application-developer/', False)], [('Kim, S., Hoang, Y., Yu, T. T., & Kanwar, Y. S. (2023). GeoYCSB: A benchmark framework for the performance and scalability evaluation of geospatial NoSQL databases. ', False), ('Big Data Research, 31', True), (', 100368. https://doi.org/10.1016/j.bdr.2023.100368', False)], [('Kot, S., & Smołka, J. (2023). A performance analysis of a cloud database on mobile devices. ', False), ('Journal of Computer Sciences Institute, 29', True), (', 360–365. https://doi.org/10.35784/jcsi.3798', False)], [('Pan, J. J., Wang, J., & Li, G. (2024). Survey of vector database management systems. ', False), ('The VLDB Journal, 33', True), (', 1591–1615. https://doi.org/10.1007/s00778-024-00864-x', False)], [('Peng, B., Zhu, Y., Liu, Y., Bo, X., Shi, H., Hong, C., Zhang, Y., & Tang, S. (2026). Graph retrieval-augmented generation: A survey. ', False), ('ACM Transactions on Information Systems, 44', True), ('(2), 1–52. https://doi.org/10.1145/3777378', False)], [('Semma, A. B., Ali, M., Saerozi, M., Mansur, M., & Kusrini, K. (2023). Cloud computing: Google Firebase Firestore optimization analysis. ', False), ('Indonesian Journal of Electrical Engineering and Computer Science, 29', True), ('(3), 1719–1728. https://doi.org/10.11591/ijeecs.v29.i3.pp1719-1728', False)], [('Shafiei, H., Khonsari, A., & Mousavi, P. (2022). Serverless computing: A survey of opportunities, challenges, and applications. ', False), ('ACM Computing Surveys, 54', True), ('(11s), 1–32. https://doi.org/10.1145/3510611', False)]]
    firestore_refs += [[('Aguilar Vera, R., Naal Jácome, A., Díaz Mendoza, J., & Gómez Gómez, O. (2023). NoSQL database modeling and management: A systematic literature review. ', False), ('Revista Facultad de Ingeniería, 32', True), ('(65), e16519. https://doi.org/10.19053/01211129.v32.n65.2023.16519', False)], [('Ali, A., Naeem, S., Anam, S., & Ahmed, M. (2023). A state of art survey for big data processing and NoSQL database architecture. ', False), ('International Journal of Computing and Digital Systems, 14', True), ('(1), 297–309. https://doi.org/10.12785/ijcds/140124', False)], [('Ferreira, S., Mendonça, J., Nogueira, B., Tiengo, W., & Andrade, E. (2025). Benchmarking consistency levels of cloud-distributed NoSQL databases using YCSB. ', False), ('IEEE Access, 13', True), (', 63428–63438. https://doi.org/10.1109/ACCESS.2025.3558923', False)], [('Hamaji, K., & Nakamoto, Y. (2024). A MongoDB document reconstruction support system using natural language processing. ', False), ('Software, 3', True), ('(2), 206–225. https://doi.org/10.3390/software3020010', False)], [('Khan, W., Kumar, T., Zhang, C., Raj, K., Roy, A. M., & Luo, B. (2023). SQL and NoSQL database software architecture performance analysis and assessments—A systematic literature review. ', False), ('Big Data and Cognitive Computing, 7', True), ('(2), 97. https://doi.org/10.3390/bdcc7020097', False)], [('Kpekpassi, D., & Faye, D. (2025). NoSQL databases: A survey. ', False), ('African Journal of Research in Computer Science and Applied Mathematics, 43', True), ('. https://doi.org/10.46298/arima.13970', False)], [('Zmaranda, D. R., Moisi, C. I., Győrödi, C. A., Győrödi, R. Ş., & Bandici, L. (2021). An analysis of the performance and configuration features of MySQL document store and Elasticsearch as an alternative backend in a data replication solution. ', False), ('Applied Sciences, 11', True), ('(24), 11590. https://doi.org/10.3390/app112411590', False)]]
    firestore_refs.sort(key=lambda ref: ref[0][0].lower())  # APA: urut alfabetis penulis
    for ref in firestore_refs:
        add_reference(doc, ref)
    add_placeholder(
        doc,
        "[Josua: add the RavenDB references and sort all entries alphabetically. Total must exceed 20 with >=80% journal "
        "articles from 2021–2026. The list now has 17 journal articles and 4 non-journal sources (21 references, 81%). "
        "Every entry must be cited in the text (e.g., in Related Work); remove any that end up uncited.]"
    )

    out_path = root_dir / "BDL_Kelompok5_PaperJICSA.docx"
    doc.save(out_path)
    print(f"Saved JICSA paper draft -> {out_path}")


if __name__ == "__main__":
    main()
