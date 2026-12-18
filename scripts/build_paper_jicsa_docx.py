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
    """Configure JICSA A4 size (21.0 x 29.7 cm), official margins, Palatino Linotype 10 pt."""
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.67)
    section.bottom_margin = Cm(2.03)
    section.left_margin = Cm(2.03)
    section.right_margin = Cm(2.03)

    normal = doc.styles["Normal"]
    normal.font.name = "Palatino Linotype"
    normal.font.size = Pt(10)
    normal.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    normal.paragraph_format.line_spacing = 1.0
    normal.paragraph_format.space_after = Pt(6)

    for level in (1, 2):
        h = doc.styles[f"Heading {level}"]
        h.font.name = "Palatino Linotype"
        h.font.bold = True
        h.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
        h.font.size = Pt(12)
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
    r_cap.font.name = "Palatino Linotype"
    r_cap.font.size = Pt(10)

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
                run.font.name = "Palatino Linotype"
                run.font.size = Pt(10)

    for r_idx, row_data in enumerate(rows):
        for c_idx, val in enumerate(row_data):
            cell = table.rows[r_idx + 1].cells[c_idx]
            cell.text = val
            for p in cell.paragraphs:
                p.paragraph_format.space_after = Pt(2)
                for run in p.runs:
                    run.font.name = "Palatino Linotype"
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
        run.font.size = Pt(10)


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
    r_title.font.size = Pt(18)

    p_auth = doc.add_paragraph()
    for txt, is_bold in [("Josua Sianturi", True), ("1*, ", False), ("Swasti Maristella Sihombing", True), ("1", False)]:
        r = p_auth.add_run(txt)
        r.bold = is_bold
        r.font.size = Pt(14)

    add_p(
        doc,
        "1 Faculty of Informatics and Electrical Engineering, Institut Teknologi Del, Sitoluama, Laguboti, Toba, 22381, INDONESIA\n"
        "*Corresponding Author: jsianturijosu@gmail.com",
        justify=False,
    )

    # Abstract & Keywords
    doc.add_heading("Abstract", level=1)
    add_p(
        doc,
        "Artificial intelligence (AI) pipelines generate heterogeneous workloads across training metadata, "
        "vector retrieval, real-time feature serving, and agent conversation logs. Selecting an appropriate "
        "document-oriented NoSQL engine requires weighing self-hosted transactional control against serverless "
        "cloud management. This study compares RavenDB (v7.2.11, Voron B+Tree storage engine) and Firebase "
        "Firestore (evaluated via Firebase Local Emulator Suite v14) across eight architectural dimensions and "
        "a controlled 100,000-document AI benchmark executed over three independent runs in Docker. "
        "RavenDB achieved 16,908.38 ± 7,686.87 ops/s on bulk insertion (versus 1,904.28 ± 184.45 ops/s on "
        "Firestore Emulator), 2.44 ± 0.39 ms on point reads (versus 4.01 ± 1.23 ms), and 17.26 ± 0.88 ms on "
        "filtered aggregation queries (versus 4,312.67 ± 964.98 ms on the in-memory emulator). Conversely, "
        "Firestore Emulator outperformed RavenDB on single-document updates (3.83 ± 0.31 ms versus 6.11 ± 1.41 ms) "
        "and requires no server provisioning in production. RavenDB consumed less container memory (~450 MB "
        "versus 1.296 GiB) and recorded 400.12 MB on disk including two auto-indexes. Mapping these results "
        "to five AI pipeline stages indicates that RavenDB suits high-volume corpus ingestion, versioned "
        "metadata, and native HNSW vector search, whereas Firestore fits real-time client state and agent "
        "chat memory. Combining both engines in a hybrid retrieval-augmented generation architecture balances "
        "ingestion throughput with responsive user interaction."
    )
    add_p(doc, "Keywords: NoSQL, Document Database, RavenDB, Firebase Firestore, AI Pipeline, Benchmark", justify=False)

    # 1. Introduction
    doc.add_heading("1. Introduction", level=1)
    add_p(
        doc,
        "Modern artificial intelligence (AI) applications process heterogeneous data types ranging from "
        "semi-structured training corpora and model metadata to low-latency inference features, agent "
        "conversation history, and dense vector embeddings for Retrieval-Augmented Generation (RAG) "
        "(Pan et al., 2024; Peng et al., 2026). Relational database management systems enforce rigid "
        "schemas and vertical scaling limits under these workloads, prompting engineering teams to adopt "
        "document-oriented NoSQL stores (Aguilar Vera et al., 2023; Khan et al., 2023)."
    )
    add_p(
        doc,
        "Within the document-store ecosystem, two architectural paradigms offer sharply different operational "
        "trade-offs. Self-hosted engines such as RavenDB prioritize deterministic local I/O, full ACID "
        "transactions, and integrated indexing through custom storage engines (Ciumac et al., 2026; Qaddara "
        "et al., 2025). Serverless cloud-managed stores such as Google Cloud Firestore abstract infrastructure "
        "provisioning, execute serializable transactions over distributed storage, and push real-time updates "
        "to web and mobile clients (Kesavan et al., 2023; Shafiei et al., 2022)."
    )
    add_p(
        doc,
        "Existing comparative studies frequently benchmark MongoDB, CouchDB, Couchbase, or Elasticsearch "
        "(Carvalho et al., 2023; Győrödi et al., 2022; Zmaranda et al., 2021), leaving direct empirical "
        "comparisons between RavenDB and Firebase Firestore under AI-oriented workloads underexplored. "
        "Practitioners designing AI pipelines need quantitative evidence on bulk ingestion, point lookups, "
        "filtered aggregations, and memory footprints before committing to either engine."
    )
    add_p(
        doc,
        "This paper evaluates RavenDB and Firebase Firestore across eight architectural dimensions and a "
        "standardized 100,000-document AI benchmark executed in Docker over three independent runs. "
        "Our contributions are threefold: (1) a structured architectural comparison covering storage engines, "
        "query models, consistency, and AI ecosystem support; (2) reproducible throughput, latency, and "
        "resource measurements across four core operations; and (3) a task-level mapping to five AI pipeline "
        "requirements illustrated through an academic RAG chatbot case study."
    )

    # 2. Related Work
    doc.add_heading("2. Related Work", level=1)
    add_p(
        doc,
        "Document-oriented NoSQL architectures trade fixed relational tables for flexible JSON or BSON "
        "records, allowing schema evolution without costly migrations (Aguilar Vera et al., 2023; Ali et al., "
        "2023; Kpekpassi & Faye, 2025). Storage-engine design governs read and write efficiency in these "
        "systems. RavenDB relies on Voron, a memory-mapped B+Tree engine with copy-on-write semantics and "
        "write-ahead logging, whereas many distributed NoSQL engines adopt log-structured merge-trees or "
        "distributed relational layers (Ciumac et al., 2026; Khan et al., 2023). By contrast, Google Cloud "
        "Firestore runs as a serverless multi-tenant service built atop Spanner, representing each document "
        "and index entry as rows in distributed tables (Google, 2026a; Kesavan et al., 2023; Shafiei et al., "
        "2022). Comparative analyses against relational and document-store alternatives confirm that "
        "storage layout and indexing mechanisms strongly dictate query speed and disk overhead (Győrödi "
        "et al., 2022; Zmaranda et al., 2021)."
    )
    add_p(
        doc,
        "Consistency guarantees and transaction isolation represent a second major axis of differentiation. "
        "Distributed NoSQL stores balance availability, partition tolerance, and consistency under the CAP "
        "theorem, often exposing tunable consistency levels that alter tail latency (Ferreira et al., 2025). "
        "Firestore enforces strong serializable isolation using pessimistic concurrency control and atomic "
        "batched writes (Google, 2026b; Kesavan et al., 2023). RavenDB provides single-node and Raft-backed "
        "cluster-wide ACID transactions for document operations while updating secondary indexes asynchronously "
        "unless clients request non-stale results (Qaddara et al., 2025). Empirical evaluations on low-power "
        "clusters and cloud-hosted mobile backends show that stricter consistency and network round-trips "
        "increase write latency compared with local or relaxed-consistency configurations (da Silva & Lima, "
        "2023; Inupakutika et al., 2022; Kot & Smołka, 2023; Semma et al., 2023)."
    )
    add_p(
        doc,
        "Recent benchmarks have expanded from standard CRUD metrics toward specialized and AI-adjacent "
        "workloads. Frameworks such as GeoYCSB extend YCSB to evaluate spatial and multi-attribute queries "
        "(Kim et al., 2023), while Carvalho et al. (2023) demonstrate wide throughput divergence across "
        "Couchbase, CouchDB, and MongoDB under mixed read/write ratios. Ciumac et al. (2026) directly "
        "benchmark RavenDB against MongoDB on up to one million records, reporting strong bulk-ingestion "
        "and key-lookup performance for RavenDB. In parallel, AI pipelines increasingly combine document "
        "metadata with natural language processing, vector similarity search, and graph-structured RAG "
        "(Google, 2026c; Hamaji & Nakamoto, 2024; Pan et al., 2024; Peng et al., 2026). Despite this "
        "convergence, no prior study pairs RavenDB and Firestore under a unified AI-document benchmark."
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
    add_p(
        doc,
        "5.1 Cold-Start Variance in RavenDB. Across three runs, RavenDB bulk insertion accelerated from "
        "8,078.25 ops/s (12.38 s) on Run 1 to 20,542.62 ops/s (4.87 s) on Run 2 and 22,104.26 ops/s (4.52 s) "
        "on Run 3, yielding a standard deviation of 7,686.87 ops/s. This cold-start gap stems from Voron "
        "warming OS memory-mapped pages and pre-allocating disk files up to 400.12 MB (covering 100,000 "
        "documents and two auto-indexes). Once the page cache stabilized after Run 1, write throughput "
        "more than doubled. By contrast, Firebase Firestore Emulator exhibited narrower bulk-insert variance "
        "(1,904.28 ± 184.45 ops/s) because it stores data inside JVM memory rather than flushing mapped B+Tree "
        "pages to disk."
    )
    add_p(
        doc,
        "5.2 Comparison with Firestore and Literature. RavenDB outperformed Firestore Emulator on bulk "
        "insertion (8.88x faster), point reads (2.44 ms versus 4.01 ms), and filtered aggregations (17.26 ms "
        "versus 4,312.67 ms), aligning with the strong ingestion and key-lookup results reported for RavenDB "
        "by Ciumac et al. (2026) and Qaddara et al. (2025). The 4.31 s aggregation latency on Firestore Emulator "
        "reflects an architectural limitation of the local Java emulator rather than production Cloud Firestore. "
        "As Kesavan et al. (2023) demonstrate, production Firestore executes queries over Spanner-backed "
        "distributed indexes so query cost scales with result-set size rather than collection size (Google, "
        "2026b). On single-document updates, Firestore Emulator achieved lower latency (3.83 ms versus 6.11 ms), "
        "illustrating the consistency-latency trade-offs documented by Carvalho et al. (2023) and Ferreira "
        "et al. (2025). Two experimental bounds apply: the two systems ran on separate laptops with different "
        "CPUs and WSL2 memory ceilings (1.916 GiB versus 3.611 GiB), and disk metrics are not equivalent "
        "because RavenDB reports full SizeOnDisk (400.12 MB) while Firestore reports estimated document size "
        "excluding indexes (65.77 MB)."
    )
    add_p(
        doc,
        "5.3 Mapping to AI Pipeline Needs and Hybrid RAG Case Study. Mapping our findings to five AI pipeline "
        "stages reveals clear complementarity. For training metadata and dataset versioning, RavenDB offers "
        "schema-flexible JSON, binary Attachments, and built-in Revisions, whereas Firestore imposes a 1 MiB "
        "per-document cap (Google, 2026a). For vector search and RAG, RavenDB v7.x provides native HNSW indexes "
        "and fast filtered queries (17.26 ms), while Firestore offers managed KNN search via find_nearest "
        "(Google, 2026c). For real-time feature serving, both engines deliver sub-5 ms local key lookups, "
        "though production Firestore incurs cloud network round-trips and per-read billing. For lightweight "
        "knowledge graphs, RavenDB supports single-round-trip document includes, whereas Firestore requires "
        "multi-query subcollection traversals. For agent memory and logging, RavenDB provides native Time "
        "Series and TTL expiration, while Firestore excels at real-time chat synchronization. In an IT Del "
        "academic RAG chatbot, storing versioned academic documents and HNSW embeddings in RavenDB while "
        "persisting active user chat sessions in Firestore pairs fast corpus ingestion with responsive client UI."
    )

    # 6. Conclusion
    doc.add_heading("6. Conclusion", level=1)
    add_p(
        doc,
        "This study evaluated RavenDB v7.2.11 and Firebase Firestore Emulator v14 across eight architectural "
        "dimensions and a 100,000-document AI benchmark. RavenDB delivered higher throughput on bulk insertion "
        "(16,908.38 ops/s), faster point lookups (2.44 ms), faster indexed aggregations (17.26 ms), and lower "
        "container memory consumption (~450 MB versus 1.296 GiB). Firebase Firestore Emulator achieved faster "
        "single-document updates (3.83 ms) and provides serverless scaling with native real-time listeners in "
        "production. Teams building AI systems should select RavenDB for self-hosted, write-intensive knowledge "
        "bases and hybrid RAG pipelines, and choose Firestore for serverless client-facing state and agent "
        "conversation history. Future work will benchmark both engines on identical hardware, measure production "
        "Cloud Firestore over live network links, and evaluate native HNSW versus Firestore KNN vector recall "
        "and latency under concurrent RAG queries."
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
    firestore_refs += [
        [('Ciumac, M., Győrödi, C. A., Győrödi, R. Ș., & Costea, F. M. (2026). Performance evaluation of MongoDB and RavenDB in IIoT-inspired data-intensive mobile and web applications. ', False), ('Future Internet, 18', True), ('(1), 57. https://doi.org/10.3390/fi18010057', False)],
        [('Qaddara, I., Alraba’nah, Y., & Hiari, M. O. (2025). Evaluation of SQL and NoSQL databases on parallel processing. ', False), ('Engineering, Technology & Applied Science Research, 15', True), ('(4), 24298–24304. https://doi.org/10.48084/etasr.10620', False)],
    ]
    firestore_refs.sort(key=lambda ref: ref[0][0].lower())  # APA: urut alfabetis penulis
    for ref in firestore_refs:
        add_reference(doc, ref)

    out_path = root_dir / "BDL_Kelompok5_PaperJICSA.docx"
    doc.save(out_path)
    print(f"Saved JICSA paper draft -> {out_path}")


if __name__ == "__main__":
    main()
