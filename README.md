# Benchmark RavenDB (12S3102 Basis Data Lanjut)

Repositori eksperimen benchmark untuk **RavenDB** dengan dataset 100.000 dokumen bertema AI.

## Struktur Direktori
- `docker-compose.yml`: Konfigurasi container RavenDB (limit 2 CPU, 4 GB RAM).
- `scripts/generate_dataset.py`: Generator dataset sintetis 100.000 record JSONL (`dataset/ai_docs_100k.jsonl`).
- `scripts/benchmark_ravendb.py`: Skrip benchmark 4 operasi wajib (`bulk_insert`, `read_by_key`, `query_filter_agg`, `update`) dengan 3 kali pengulangan, menghitung throughput, avg/p95/p99 latency, dan storage stats.
- `scripts/plot_results.py`: Pembuat grafik resolusi 300 DPI dari hasil CSV.
- `results/`: Output CSV mentah, ringkasan Mean ± SD, dan grafik PNG.

## Cara Menjalankan
1. Jalankan RavenDB via Docker:
   ```bash
   docker compose up -d
   ```
   Akses Studio RavenDB di `http://localhost:8080`.
2. Install dependensi Python:
   ```bash
   pip install -r requirements.txt
   ```
3. Generate dataset 100.000 record:
   ```bash
   python scripts/generate_dataset.py
   ```
4. Jalankan benchmark (3 kali pengulangan):
   ```bash
   python scripts/benchmark_ravendb.py --runs 3
   ```
5. Buat grafik hasil:
   ```bash
   python scripts/plot_results.py
   ```

---

# Benchmark Firebase Firestore (Emulator)

Firestore dijalankan sebagai **Firebase Emulator di Docker** dengan batas sumber daya yang sama seperti RavenDB (2 CPU, 4 GB), memakai dataset, seed, jumlah operasi, dan format CSV yang sama.

## Struktur Tambahan
- `docker/firestore/Dockerfile`: image Firebase CLI 14 + Java 21 untuk Firestore Emulator.
- `docker/firestore/firebase.json`: konfigurasi port emulator (Firestore `8085`, Emulator UI `4000`).
- `scripts/benchmark_firestore.py`: benchmark 4 operasi wajib (`bulk_insert`, `read_by_key`, `query_filter_agg`, `update`), 3 kali pengulangan.
- `scripts/plot_comparison.py`: grafik Firestore dan grafik perbandingan RavenDB vs Firestore.
- `results/firestore_*.csv`, `results/firestore_benchmark_chart.png`, `results/comparison_benchmark_chart.png`.

## Cara Menjalankan
1. Hentikan RavenDB agar sumber daya tidak terbagi, lalu build & jalankan emulator:
   ```bash
   docker compose stop ravendb
   docker compose up -d --build firestore
   ```
   Emulator UI: `http://localhost:4000`
2. Install dependensi Python dan generate dataset (jika belum):
   ```bash
   pip install -r requirements.txt
   python scripts/generate_dataset.py
   ```
3. Jalankan benchmark (3 kali pengulangan):
   ```bash
   # PowerShell
   $env:FIRESTORE_EMULATOR_HOST = "localhost:8085"
   python scripts/benchmark_firestore.py --runs 3
   ```
4. Buat grafik:
   ```bash
   python scripts/plot_comparison.py
   ```

## Catatan Metodologi
- **Bulk insert** memakai `WriteBatch` 500 dokumen per batch (batas Firestore untuk satu batched write); RavenDB memakai 1.000 dokumen per request. Karena itu latensi bulk insert (per batch) tidak dibandingkan langsung; yang dibandingkan adalah throughput (dokumen/detik).
- **Agregasi**: Firestore tidak memiliki `GROUP BY`, sehingga "jumlah dokumen per kategori" dijalankan sebagai 6 query `count()` dalam satu operasi.
- **Storage**: emulator tidak menyediakan statistik disk, sehingga ukuran dihitung dengan rumus ukuran dokumen Firestore (tanpa indeks). Nilai ini tidak setara langsung dengan `SizeOnDisk` RavenDB.
- **Emulator ≠ produksi**: emulator berjalan lokal tanpa latensi jaringan dan tanpa arsitektur terdistribusi Firestore asli, sehingga hasilnya menggambarkan perilaku mesin query, bukan performa layanan cloud.
