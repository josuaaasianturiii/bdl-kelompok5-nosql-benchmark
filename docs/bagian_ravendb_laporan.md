# Draf Bagian RavenDB — Laporan & Bahan Paper (Kelompok 5)

- **Penanggung Jawab**: Josua Sianturi (`12S24035`)
- **Basis Data**: RavenDB (`ravendb/ravendb:latest` via Docker)
- **Catatan Penting (Turnitin)**: Gunakan draf ini sebagai kerangka dan sumber data terverifikasi. Saat memindahkan ke dokumen final (`.docx`), **parafrasekan narasinya dengan kalimatmu sendiri** agar skor *AI Detection* tetap di bawah 25% dan *Similarity* di bawah 15%.

---

## 1. Profil Lengkap RavenDB (Dimensi 1–7)

### 1.1 Tujuan dan Latar Belakang
RavenDB adalah basis data NoSQL berorientasi dokumen (*document-oriented database*) yang dikembangkan oleh **Hibernating Rhinos** (dipimpin oleh Oren Eini / Ayende Rahien) dan pertama kali dirilis pada tahun 2010. Basis data ini dibangun di atas platform .NET (C#) dengan tujuan mengatasi masalah *object-relational impedance mismatch* pada basis data relasional serta kerumitan konfigurasi yang kerap ditemui pada sistem terdistribusi awal. RavenDB dirancang agar pengembang dapat menyimpan objek aplikasi secara langsung sebagai dokumen JSON tanpa skema kaku, namun tetap memperoleh jaminan transaksi ACID yang setara dengan RDBMS tradisional.

### 1.2 Model Data
RavenDB menyimpan data dalam bentuk **dokumen JSON** (*schema-flexible*), di mana setiap dokumen memiliki pengenal unik (`Id`) dan blok `@metadata` (yang mencatat nama koleksi `@collection`, `@change-vector`, serta informasi fitur tambahan). Selain dokumen JSON standar dengan struktur bersarang (*nested objects* dan *arrays*), RavenDB menyediakan tipe data khusus di dalam ekosistemnya tanpa memerlukan layanan eksternal terpisah, yaitu:
- **Attachments**: penyimpanan file biner yang tertaut langsung ke dokumen (berguna untuk file PDF/gambar dalam pipeline AI).
- **Counters & Time Series**: tipe data numerik terdistribusi dan deret waktu bawaan untuk metrik/log.
- **Revisions**: pelacakan riwayat perubahan dokumen secara otomatis.

### 1.3 Struktur Penyimpanan dan Arsitektur
Berbeda dari banyak basis data NoSQL lain yang memakai *LSM-Tree* (seperti RocksDB) atau *WiredTiger*, RavenDB menggunakan mesin penyimpanan buatan sendiri bernama **Voron**.
- **Struktur Internal**: Voron adalah *memory-mapped transactional B+Tree storage engine* (terinspirasi dari LMDB) yang beroperasi langsung di atas berkas memori terpetakan (*memory-mapped files*) dengan mekanisme *Copy-on-Write* (CoW) dan *Write-Ahead Logging* (WAL) untuk menjamin keamanan data saat terjadi kegagalan daya.
- **Mesin Indeks**: Untuk pengindeksan dan pencarian teks penuh, RavenDB menggunakan **Corax** (mesin indeks modern buatan RavenDB sejak versi 6.x) atau **Lucene.NET**. Pada versi 7.x, RavenDB juga mendukung indeks vektor berbasis **HNSW** (*Hierarchical Navigable Small World*).
- **Arsitektur Node, Replikasi, dan Sharding**: RavenDB mengadopsi arsitektur klaster **multi-master / peer-to-peer** untuk replikasi data di tingkat *Database Group* menggunakan **Raft consensus** pada layer manajemen klaster. Mulai versi 6.0 ke atas, RavenDB mendukung **sharding** horizontal secara *native* untuk memecah data lintas *shard* berdasarkan *bucket* ID.

### 1.4 Bahasa Query dan API
RavenDB menggunakan **RQL (Raven Query Language)** yang sintaksnya menyerupai SQL (`from AiDocs where category = $cat and token_count > $min`), sehingga mudah dipelajari oleh pengguna yang terbiasa dengan SQL.
- **Auto-Indexing**: Keunikan utama RavenDB adalah kemampuannya membuat indeks secara otomatis (*auto-index*) ketika menerima pola *query* baru yang belum memiliki indeks, lalu mengoptimalkan indeks tersebut seiring waktu.
- **API & Agregasi**: Menyediakan **REST HTTP API** bawaan, dukungan *Map-Reduce* untuk agregasi kompleks, serta SDK resmi untuk C#, Java, Node.js, Go, dan Python.

### 1.5 Konsistensi dan Transaksi
Dalam kerangka **Teorema CAP**, RavenDB bersifat fleksibel (*tunable*) tergantung level operasinya:
- **Penyimpanan Dokumen (ACID penuh)**: Operasi baca/tulis berdasarkan *document ID* dan *cluster-wide transactions* (via Raft) menjamin **konsistensi kuat (ACID)** secara penuh.
- **Pengindeksan (*Eventual Consistency*)**: Pembaruan indeks dijalankan secara asinkron di latar belakang agar operasi *write* tetap berlatensi rendah. Oleh karena itu, hasil *query* bersifat *eventually consistent* secara *default*, meskipun klien dapat meminta *strong consistency* pada *query* tertentu menggunakan parameter `WaitForNonStaleResults`.

### 1.6 Skalabilitas dan Ketersediaan
- **Skalabilitas**: Mendukung *vertical scaling* (penambahan RAM sangat berdampak karena Voron memanfaatkan *OS page cache*) dan *horizontal scaling* melalui **sharding** (sejak v6.0) serta penambahan *replica node* pada *Database Group*.
- **Toleransi Kegagalan & Pemulihan**: Menggunakan protokol Raft untuk memilih *leader* klaster secara otomatis jika terjadi kegagalan node, serta mendukung *automated incremental backups* ke disk lokal maupun *cloud storage* (S3/Azure Blob).

### 1.7 Ekosistem dan Operasional
- **Lisensi & Biaya**: Tersedia dalam edisi **Community** (lisensi AGPLv3, gratis untuk dijalankan di Docker/lokal dengan batasan jumlah *core*/fitur klaster tertentu) serta edisi komersial (**Developer**, **Professional**, **Enterprise**).
- **Layanan Cloud**: Tersedia layanan terkelola **RavenDB Cloud**.
- **Integrasi AI & Python**: Mendukung integrasi melalui SDK Python maupun REST API standar, serta mulai mendukung alur kerja **RAG** melalui fitur *Vector Search* bawaan dan *Embeddings Generation* di versi terbaru.

---

## 2. Dokumentasi Eksperimen Benchmark RavenDB (Dimensi 8)

### 2.1 Spesifikasi Lingkungan Uji
- **Perangkat Keras**: AMD Ryzen 5 7535HS (6 cores, 12 threads), RAM 8 GB (7.21 GB *usable*).
- **Sistem Operasi**: Microsoft Windows 11 Home Single Language (64-bit).
- **Lingkungan Container**: Docker (`ravendb/ravendb:latest`, nama container `bdl-ravendb`), batas resource container **2.0 CPU** dan **4 GB RAM**.
- **Alat Uji**: Skrip Python 3.14.7 ([benchmark_ravendb.py](file:///C:/Users/HP/.gemini/antigravity/scratch/nosql-benchmark-ravendb/scripts/benchmark_ravendb.py)) melalui persistent HTTP session (`requests.Session`).

### 2.2 Dataset Uji
Dataset sintetis bertema AI dibuat secara deterministik (`seed=42`) menggunakan [generate_dataset.py](file:///C:/Users/HP/.gemini/antigravity/scratch/nosql-benchmark-ravendb/scripts/generate_dataset.py) sebanyak **100.000 dokumen JSONL** (ukuran mentah **66,60 MB**). Setiap dokumen memuat `doc_id`, `title`, `content`, `category` (6 kategori), `source`, `token_count`, `relevance_score`, `is_verified`, `tags`, `created_at`, serta vektor *embedding* 16-dimensi.

### 2.3 Hasil Eksperimen (3 Kali Pengulangan)
Setiap pengujian diulang 3 kali pada database yang di-reset bersih sebelum tiap putaran (`ensure_clean_database`).

| Operasi | Total Ops / Run | Waktu Total (detik) | Throughput (ops/detik) | Avg Latency (ms) | p95 Latency (ms) | p99 Latency (ms) |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| **Bulk Insert** (batch 1.000) | 100.000 | 7,257 ± 4,439 | **16.908,38 ± 7.686,87** | 72,53 ± 44,39 | 137,32 ± 120,04 | 208,96 ± 223,92 |
| **Read by Key** (`GET /docs`) | 1.000 | 2,437 ± 0,394 | **417,09 ± 62,57** | 2,44 ± 0,39 | 3,42 ± 0,53 | 5,52 ± 3,12 |
| **Query Filter & Agg** (RQL) | 200 | 3,451 ± 0,175 | **58,05 ± 2,96** | 17,26 ± 0,88 | 26,21 ± 3,31 | 28,98 ± 3,92 |
| **Update** (`PATCH` per doc) | 1.000 | 6,110 ± 1,405 | **169,03 ± 35,15** | 6,11 ± 1,41 | 9,58 ± 2,12 | 16,94 ± 3,81 |

- **Ukuran Penyimpanan di Disk**: **400,12 MB** (dengan 2 *auto-index* yang terbentuk otomatis dari *query* filter dan agregasi *Map-Reduce*).
- **Grafik Hasil**: Lihat `results/ravendb_benchmark_chart.png`.

### 2.4 Analisis Kritis Hasil Eksperimen
1. **Fenomena *Cold Start* pada Bulk Insert**: Pada Run 1, *throughput* `bulk_insert` tercatat `8.078,25 ops/s` (123,75 ms/batch), sedangkan pada Run 2 dan Run 3 melonjak menjadi `20.542,62 ops/s` dan `22.104,26 ops/s`. Hal ini terjadi karena pada Run 1, mesin penyimpanan **Voron** dan volume Docker baru pertama kali mengalokasikan berkas *memory-mapped* di disk, sedangkan pada Run 2–3 halaman memori OS dan *buffer pool* sudah hangat (*warmed up*).
2. **Efisiensi Read by Key vs Query Filter/Agregasi**: Pengambilan dokumen berdasarkan *key* mencapai latensi rata-rata sangat rendah (**2,44 ms**) karena langsung menelusuri B+Tree di Voron tanpa melewati mesin indeks. Sebaliknya, `query_filter_agg` mencatat latensi rata-rata **17,26 ms** (p99 **28,98 ms**) karena melibatkan pemrosesan RQL dan eksekusi *auto-index* (termasuk agregasi `group by` Map-Reduce).
3. **Overhead Ukuran Penyimpanan (66,60 MB → 400,12 MB)**: Kenaikan ukuran penyimpanan sebesar ~6 kali lipat dari JSONL mentah disebabkan oleh struktur penyimpan biner internal RavenDB, *journal/WAL* Voron yang dialokasikan di awal (*pre-allocated scratch/journal files*), serta penyimpanan 2 *auto-index* untuk mendukung *query* filter dan agregasi.

---

## 3. Pemetaan RavenDB terhadap 5 Kebutuhan Pipeline AI

1. **Penyimpanan Data Latih dan Metadata**: **Sangat Cocok**. Model dokumen JSON *schema-flexible* memudahkan penyimpanan teks mentah, label, dan *hyperparameter*, ditambah fitur **Attachments** dan **Revisions** bawaan untuk melacak versi dataset latih.
2. **Vector Search dan RAG**: **Cocok (dengan syarat versi ≥ 7.0)**. Sejak RavenDB 7.0, tersedia dukungan indeks vektor **HNSW** secara *native* untuk pencarian kemiripan (*similarity search*), meskipun untuk skala ratusan juta vektor murni, *vector database* khusus (seperti Qdrant/Milvus) masih lebih optimal.
3. **Feature Store dan Inferensi Real-Time**: **Cukup Cocok untuk Latensi Rendah Moderat**. Dengan latensi *read by key* ~2,44 ms melalui HTTP dan *aggressive caching* di sisi klien, RavenDB mampu melayani fitur terstruktur, meski untuk kebutuhan *sub-millisecond* ekstrem tetap kalah cepat dibanding *in-memory key-value store* seperti Redis.
4. **Knowledge Graph**: **Cukup Cocok untuk Relasi Sederhana**. RavenDB bukan *graph database* murni, namun fitur **`include()`** memungkinkan pengambilan dokumen yang saling berelasi dalam satu *round-trip* jaringan, cocok untuk skenario *lightweight GraphRAG* tanpa perlu memelihara *engine* graf terpisah.
5. **Logging, Monitoring, dan Memori Agen**: **Sangat Cocok**. Fitur bawaan **Time Series** mendukung pencatatan metrik latensi/token LLM, sedangkan fitur **Document Expiration (TTL)** memudahkan penghapusan otomatis memori percakapan agen/chatbot yang sudah kedaluwarsa.
