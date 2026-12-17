"""Benchmark Firebase Firestore (Emulator) across the same 4 operations as benchmark_ravendb.py.

Operasi, jumlah operasi, seed, dan format CSV sengaja dibuat identik dengan
scripts/benchmark_ravendb.py supaya hasil kedua basis data dapat dibandingkan
secara adil (dimensi 8 - Performansi).

Perbedaan yang disebabkan desain Firestore (wajib dijelaskan di bagian Metode):
  * Bulk insert memakai WriteBatch (default 500 dokumen/batch; batas resmi Firestore
    untuk satu batched write). RavenDB memakai 1.000 dokumen/request.
  * Firestore tidak memiliki GROUP BY. Agregasi "jumlah dokumen per kategori"
    dijalankan sebagai 6 query count() (satu per kategori) dalam satu operasi.
  * Ukuran storage dihitung dengan rumus ukuran dokumen resmi Firestore
    (tanpa ukuran indeks), karena emulator tidak menyediakan statistik disk.

Cara pakai (PowerShell):
    $env:FIRESTORE_EMULATOR_HOST = "localhost:8085"
    python scripts/benchmark_firestore.py --limit 1000 --runs 1   # uji coba cepat
    python scripts/benchmark_firestore.py --runs 3                # benchmark penuh
"""

import argparse
import csv
import json
import os
import random
import statistics
import subprocess
import time
from pathlib import Path
from typing import Any

import numpy as np
import requests
from google.cloud import firestore
from google.cloud.firestore_v1.base_query import FieldFilter

COLLECTION = "AiDocs"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def load_dataset(path: Path, limit: int | None = None) -> list[dict[str, Any]]:
    """Load JSONL records from disk."""
    records: list[dict[str, Any]] = []
    with path.open("r", encoding="utf-8") as f:
        for line in f:
            records.append(json.loads(line))
            if limit and len(records) >= limit:
                break
    return records


def summarize_latencies(
    operation: str,
    run_idx: int,
    latencies_sec: list[float],
    total_ops: int,
    total_elapsed_sec: float,
) -> dict[str, Any]:
    """Compute throughput and latency percentiles (ms) - same formula as RavenDB script."""
    lat_ms = np.array(latencies_sec, dtype=np.float64) * 1000.0
    return {
        "run": run_idx,
        "operation": operation,
        "total_ops": total_ops,
        "total_time_s": round(total_elapsed_sec, 4),
        "throughput_ops_s": round(total_ops / total_elapsed_sec, 2),
        "avg_latency_ms": round(float(np.mean(lat_ms)), 3),
        "p95_latency_ms": round(float(np.percentile(lat_ms, 95)), 3),
        "p99_latency_ms": round(float(np.percentile(lat_ms, 99)), 3),
    }


def value_size(v: Any) -> int:
    """Storage size of a Firestore value (per official 'Storage size calculations')."""
    if v is None or isinstance(v, bool):
        return 1
    if isinstance(v, (int, float)):
        return 8
    if isinstance(v, str):
        return len(v.encode("utf-8")) + 1
    if isinstance(v, list):
        return sum(value_size(x) for x in v)
    if isinstance(v, dict):
        return sum(len(k.encode("utf-8")) + 1 + value_size(x) for k, x in v.items())
    return len(str(v).encode("utf-8")) + 1


def document_size(collection: str, doc_id: str, data: dict[str, Any]) -> int:
    """Document name size + field sizes + 32 bytes overhead."""
    name_size = len(collection.encode("utf-8")) + 1 + len(doc_id.encode("utf-8")) + 1 + 16
    return name_size + value_size(data) + 32


def docker_mem_usage(container: str) -> str:
    """Return 'used / limit' memory string from docker stats (empty if unavailable)."""
    try:
        out = subprocess.run(
            ["docker", "stats", "--no-stream", "--format", "{{.MemUsage}}", container],
            capture_output=True, text=True, timeout=30,
        )
        return out.stdout.strip()
    except (OSError, subprocess.SubprocessError):
        return ""


class FirestoreBench:
    """Thin wrapper around the official google-cloud-firestore client."""

    def __init__(self, emulator_host: str, project: str) -> None:
        os.environ["FIRESTORE_EMULATOR_HOST"] = emulator_host
        self.emulator_host = emulator_host
        self.project = project
        self.db = firestore.Client(project=project)
        self.col = self.db.collection(COLLECTION)

    def ensure_clean_database(self) -> None:
        """Delete ALL documents in the emulator (emulator-only REST endpoint)."""
        url = (
            f"http://{self.emulator_host}/emulator/v1/projects/{self.project}"
            "/databases/(default)/documents"
        )
        requests.delete(url, timeout=120).raise_for_status()

    def bulk_insert_batch(self, batch: list[dict[str, Any]]) -> None:
        wb = self.db.batch()
        for doc in batch:
            wb.set(self.col.document(doc["doc_id"]), doc)
        wb.commit()

    def read_by_key(self, doc_id: str) -> dict[str, Any] | None:
        return self.col.document(doc_id).get().to_dict()

    def filter_query(self, cat: str, min_tokens: int) -> list[Any]:
        q = (
            self.col.where(filter=FieldFilter("category", "==", cat))
            .where(filter=FieldFilter("token_count", ">", min_tokens))
            .limit(50)
        )
        return list(q.stream())

    def count_per_category(self, categories: list[str]) -> dict[str, int]:
        result = {}
        for cat in categories:
            agg = self.col.where(filter=FieldFilter("category", "==", cat)).count(alias="total")
            result[cat] = agg.get()[0][0].value
        return result

    def update_one(self, doc_id: str, new_score: float) -> None:
        self.col.document(doc_id).update({"relevance_score": new_score, "updated": True})


# ---------------------------------------------------------------------------
# Benchmark
# ---------------------------------------------------------------------------
def run_single_iteration(
    client: FirestoreBench,
    records: list[dict[str, Any]],
    run_idx: int,
    batch_size: int,
    read_ops: int,
    query_ops: int,
    update_ops: int,
    seed: int,
    container: str,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Execute all 4 benchmark phases once on a fresh database."""
    rng = random.Random(seed + run_idx)  # sama dengan skrip RavenDB
    doc_ids = [r["doc_id"] for r in records]
    categories = sorted({r["category"] for r in records})

    client.ensure_clean_database()
    results: list[dict[str, Any]] = []

    # 1. Bulk Insert
    batch_latencies: list[float] = []
    t0 = time.perf_counter()
    for start in range(0, len(records), batch_size):
        batch = records[start : start + batch_size]
        t_s = time.perf_counter()
        client.bulk_insert_batch(batch)
        batch_latencies.append(time.perf_counter() - t_s)
    results.append(
        summarize_latencies("bulk_insert", run_idx, batch_latencies, len(records), time.perf_counter() - t0)
    )

    # 2. Read by Key
    read_sample = rng.choices(doc_ids, k=read_ops)
    lat: list[float] = []
    t0 = time.perf_counter()
    for doc_id in read_sample:
        t_s = time.perf_counter()
        client.read_by_key(doc_id)
        lat.append(time.perf_counter() - t_s)
    results.append(summarize_latencies("read_by_key", run_idx, lat, read_ops, time.perf_counter() - t0))

    # 3. Filter & Aggregation Query (warm-up sekali sebelum diukur, seperti RavenDB)
    client.filter_query(categories[0], 500)
    client.count_per_category(categories)

    lat = []
    t0 = time.perf_counter()
    for i in range(query_ops):
        t_s = time.perf_counter()
        if i % 4 == 0:
            client.count_per_category(categories)
        else:
            client.filter_query(categories[i % len(categories)], 500)
        lat.append(time.perf_counter() - t_s)
    results.append(summarize_latencies("query_filter_agg", run_idx, lat, query_ops, time.perf_counter() - t0))

    # 4. Update
    update_sample = rng.choices(doc_ids, k=update_ops)
    lat = []
    t0 = time.perf_counter()
    for doc_id in update_sample:
        t_s = time.perf_counter()
        client.update_one(doc_id, round(rng.uniform(0.5, 1.0), 4))
        lat.append(time.perf_counter() - t_s)
    results.append(summarize_latencies("update", run_idx, lat, update_ops, time.perf_counter() - t0))

    # Storage (estimasi rumus resmi) + RAM container
    est_bytes = sum(document_size(COLLECTION, r["doc_id"], r) for r in records)
    count = client.col.count().get()[0][0].value
    db_info = {
        "run": run_idx,
        "count_of_documents": count,
        "estimated_doc_storage_mb": round(est_bytes / (1024 * 1024), 2),
        "container_mem_usage": docker_mem_usage(container),
    }
    return results, db_info


def aggregate_runs(raw_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Mean and Standard Deviation across runs - same format as ravendb_summary.csv."""
    ops: list[str] = []
    for row in raw_rows:
        if row["operation"] not in ops:
            ops.append(row["operation"])
    metrics = ["total_time_s", "throughput_ops_s", "avg_latency_ms", "p95_latency_ms", "p99_latency_ms"]
    summary: list[dict[str, Any]] = []
    for op in ops:
        op_rows = [r for r in raw_rows if r["operation"] == op]
        out: dict[str, Any] = {"operation": op, "runs": len(op_rows)}
        for m in metrics:
            vals = [float(r[m]) for r in op_rows]
            out[f"{m}_mean"] = round(statistics.mean(vals), 3)
            out[f"{m}_std"] = round(statistics.stdev(vals) if len(vals) > 1 else 0.0, 3)
        summary.append(out)
    return summary


def write_csv(path: Path, rows: list[dict[str, Any]]) -> None:
    if not rows:
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    root_dir = Path(__file__).resolve().parent.parent
    p = argparse.ArgumentParser(description="Benchmark Firebase Firestore Emulator with 100k AI dataset.")
    p.add_argument("--host", default=os.environ.get("FIRESTORE_EMULATOR_HOST", "localhost:8085"))
    p.add_argument("--project", default="demo-bdl-kelompok5")
    p.add_argument("--dataset", default=str(root_dir / "dataset" / "ai_docs_100k.jsonl"))
    p.add_argument("--runs", type=int, default=3)
    p.add_argument("--batch-size", type=int, default=500, help="Docs per WriteBatch (Firestore limit 500).")
    p.add_argument("--read-ops", type=int, default=1000)
    p.add_argument("--query-ops", type=int, default=200)
    p.add_argument("--update-ops", type=int, default=1000)
    p.add_argument("--limit", type=int, default=None, help="Optional record limit for quick test.")
    p.add_argument("--seed", type=int, default=42)
    p.add_argument("--container", default="bdl-firestore")
    p.add_argument("--prefix", default="firestore", help="Prefix nama file CSV di folder results/.")
    args = p.parse_args()

    records = load_dataset(Path(args.dataset), limit=args.limit)
    print(f"Loaded {len(records):,} records from {args.dataset}")
    print(f"Firestore Emulator: {args.host} (project {args.project})")

    client = FirestoreBench(args.host, args.project)
    all_raw: list[dict[str, Any]] = []
    all_stats: list[dict[str, Any]] = []

    for run_idx in range(1, args.runs + 1):
        print(f"\n--- Run {run_idx}/{args.runs} ---")
        raw_rows, db_info = run_single_iteration(
            client, records, run_idx, args.batch_size, args.read_ops,
            args.query_ops, args.update_ops, args.seed, args.container,
        )
        all_raw.extend(raw_rows)
        all_stats.append(db_info)
        for r in raw_rows:
            print(
                f"  {r['operation']:<18} | {r['throughput_ops_s']:>10.2f} ops/s | "
                f"avg={r['avg_latency_ms']:.2f} ms | p95={r['p95_latency_ms']:.2f} ms | "
                f"p99={r['p99_latency_ms']:.2f} ms"
            )
        print(f"  Storage stats: {db_info}")

    summary = aggregate_runs(all_raw)
    results_dir = root_dir / "results"
    write_csv(results_dir / f"{args.prefix}_raw_runs.csv", all_raw)
    write_csv(results_dir / f"{args.prefix}_summary.csv", summary)
    write_csv(results_dir / f"{args.prefix}_storage_stats.csv", all_stats)

    print("\n=== Summary (Mean +/- StdDev) ===")
    for s in summary:
        print(
            f"{s['operation']:<18} | throughput={s['throughput_ops_s_mean']} +/- {s['throughput_ops_s_std']} ops/s | "
            f"avg={s['avg_latency_ms_mean']} +/- {s['avg_latency_ms_std']} ms"
        )
    print(f"\nSaved CSV results to: {results_dir}")


if __name__ == "__main__":
    main()
