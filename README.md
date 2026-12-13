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
