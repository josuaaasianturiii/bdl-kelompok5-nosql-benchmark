"""Benchmark RavenDB across 4 required operations (Bulk Insert, Read by Key, Filter/Agg Query, Update).

Uses RavenDB's official REST API over a persistent HTTP session so it works cleanly
on Python 3.10+ without native C-extension build issues.
"""

import argparse
import csv
import json
import random
import statistics
import time
from pathlib import Path
from typing import Any

import numpy as np
import requests


class RavenDBClient:
    """Lightweight RavenDB HTTP client for benchmarking."""

    def __init__(self, base_url: str, db_name: str, timeout: int = 120) -> None:
        self.base_url = base_url.rstrip("/")
        self.db_name = db_name
        self.timeout = timeout
        self.session = requests.Session()

    def ensure_clean_database(self) -> None:
        """Delete the benchmark database if it exists, then recreate it."""
        self.session.delete(
            f"{self.base_url}/admin/databases",
            json={"DatabaseNames": [self.db_name], "HardDelete": True},
            timeout=self.timeout,
        )
        resp = self.session.put(
            f"{self.base_url}/admin/databases?name={self.db_name}",
            json={"DatabaseName": self.db_name},
            timeout=self.timeout,
        )
        resp.raise_for_status()

    def bulk_insert_batch(self, batch: list[dict[str, Any]]) -> None:
        """Insert a batch of documents via RavenDB /bulk_docs endpoint."""
        commands = [
            {
                "Id": f"aidocs/{doc['doc_id']}",
                "Type": "PUT",
                "Document": {
                    **doc,
                    "@metadata": {"@collection": "AiDocs"},
                },
            }
            for doc in batch
        ]
        resp = self.session.post(
            f"{self.base_url}/databases/{self.db_name}/bulk_docs",
            json={"Commands": commands},
            timeout=self.timeout,
        )
        resp.raise_for_status()

    def read_by_key(self, doc_id: str) -> dict[str, Any]:
        """Fetch a single document by its RavenDB document ID."""
        resp = self.session.get(
            f"{self.base_url}/databases/{self.db_name}/docs",
            params={"id": f"aidocs/{doc_id}"},
            timeout=self.timeout,
        )
        resp.raise_for_status()
        return resp.json()

    def run_rql_query(self, rql: str, params: dict[str, Any] | None = None) -> dict[str, Any]:
        """Execute an RQL query (filter or aggregation)."""
        payload: dict[str, Any] = {"Query": rql}
        if params:
            payload["QueryParameters"] = params
        resp = self.session.post(
            f"{self.base_url}/databases/{self.db_name}/queries",
            json=payload,
            timeout=self.timeout,
        )
        resp.raise_for_status()
        return resp.json()

    def update_one(self, doc_id: str, new_score: float) -> None:
        """Update a single field on a document using RavenDB PATCH command."""
        payload = {
            "Commands": [
                {
                    "Id": f"aidocs/{doc_id}",
                    "Type": "PATCH",
                    "Patch": {
                        "Script": "this.relevance_score = args.score; this.updated = true;",
                        "Values": {"score": new_score},
                    },
                }
            ]
        }
        resp = self.session.post(
            f"{self.base_url}/databases/{self.db_name}/bulk_docs",
            json=payload,
            timeout=self.timeout,
        )
        resp.raise_for_status()

    def get_stats(self) -> dict[str, Any]:
        """Retrieve database storage and document statistics."""
        resp = self.session.get(
            f"{self.base_url}/databases/{self.db_name}/stats",
            timeout=self.timeout,
        )
        resp.raise_for_status()
        return resp.json()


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
    """Compute throughput and latency percentiles (ms) for one operation run."""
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


def run_single_iteration(
    client: RavenDBClient,
    records: list[dict[str, Any]],
    run_idx: int,
    batch_size: int,
    read_ops: int,
    query_ops: int,
    update_ops: int,
    seed: int,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Execute all 4 benchmark phases once on a fresh database."""
    rng = random.Random(seed + run_idx)
    doc_ids = [r["doc_id"] for r in records]
    categories = sorted({r["category"] for r in records})

    client.ensure_clean_database()
    results: list[dict[str, Any]] = []

    # 1. Bulk Insert
    batch_latencies: list[float] = []
    t0_bulk = time.perf_counter()
    for start in range(0, len(records), batch_size):
        batch = records[start : start + batch_size]
        t_s = time.perf_counter()
        client.bulk_insert_batch(batch)
        batch_latencies.append(time.perf_counter() - t_s)
    t_bulk = time.perf_counter() - t0_bulk
    results.append(
        summarize_latencies(
            "bulk_insert",
            run_idx,
            batch_latencies,
            total_ops=len(records),
            total_elapsed_sec=t_bulk,
        )
    )

    # 2. Read by Key
    read_sample = rng.choices(doc_ids, k=read_ops)
    read_latencies: list[float] = []
    t0_read = time.perf_counter()
    for doc_id in read_sample:
        t_s = time.perf_counter()
        client.read_by_key(doc_id)
        read_latencies.append(time.perf_counter() - t_s)
    t_read = time.perf_counter() - t0_read
    results.append(
        summarize_latencies("read_by_key", run_idx, read_latencies, read_ops, t_read)
    )

    # 3. Filter & Aggregation Query (warm up auto-index once before timing)
    client.run_rql_query(
        "from AiDocs where category = $cat and token_count > $min limit 50",
        {"cat": categories[0], "min": 500},
    )
    client.run_rql_query("from AiDocs group by category select category, count() as total")
    # Wait briefly for async auto-index catch-up
    time.sleep(2.0)

    query_latencies: list[float] = []
    t0_query = time.perf_counter()
    for i in range(query_ops):
        t_s = time.perf_counter()
        if i % 4 == 0:
            client.run_rql_query(
                "from AiDocs group by category select category, count() as total"
            )
        else:
            cat = categories[i % len(categories)]
            client.run_rql_query(
                "from AiDocs where category = $cat and token_count > $min limit 50",
                {"cat": cat, "min": 500},
            )
        query_latencies.append(time.perf_counter() - t_s)
    t_query = time.perf_counter() - t0_query
    results.append(
        summarize_latencies("query_filter_agg", run_idx, query_latencies, query_ops, t_query)
    )

    # 4. Update
    update_sample = rng.choices(doc_ids, k=update_ops)
    update_latencies: list[float] = []
    t0_upd = time.perf_counter()
    for doc_id in update_sample:
        t_s = time.perf_counter()
        client.update_one(doc_id, round(rng.uniform(0.5, 1.0), 4))
        update_latencies.append(time.perf_counter() - t_s)
    t_upd = time.perf_counter() - t0_upd
    results.append(
        summarize_latencies("update", run_idx, update_latencies, update_ops, t_upd)
    )

    stats = client.get_stats()
    db_info = {
        "run": run_idx,
        "count_of_documents": stats.get("CountOfDocuments"),
        "count_of_indexes": stats.get("CountOfIndexes"),
        "size_on_disk_mb": round(stats.get("SizeOnDisk", {}).get("SizeInBytes", 0) / (1024 * 1024), 2),
    }
    return results, db_info


def aggregate_runs(raw_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Compute Mean and Standard Deviation across repeated runs for each operation."""
    ops = []
    for row in raw_rows:
        if row["operation"] not in ops:
            ops.append(row["operation"])

    summary_rows: list[dict[str, Any]] = []
    metrics = ["total_time_s", "throughput_ops_s", "avg_latency_ms", "p95_latency_ms", "p99_latency_ms"]
    for op in ops:
        op_rows = [r for r in raw_rows if r["operation"] == op]
        row_out: dict[str, Any] = {"operation": op, "runs": len(op_rows)}
        for m in metrics:
            vals = [float(r[m]) for r in op_rows]
            mean_v = statistics.mean(vals)
            std_v = statistics.stdev(vals) if len(vals) > 1 else 0.0
            row_out[f"{m}_mean"] = round(mean_v, 3)
            row_out[f"{m}_std"] = round(std_v, 3)
        summary_rows.append(row_out)
    return summary_rows


def write_csv(path: Path, rows: list[dict[str, Any]]) -> None:
    """Save list of dicts to CSV."""
    if not rows:
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    root_dir = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(description="Benchmark RavenDB with 100k AI dataset.")
    parser.add_argument("--url", default="http://localhost:8080", help="RavenDB URL.")
    parser.add_argument("--db", default="bdl_benchmark", help="Database name.")
    parser.add_argument(
        "--dataset",
        default=str(root_dir / "dataset" / "ai_docs_100k.jsonl"),
        help="Path to JSONL dataset.",
    )
    parser.add_argument("--runs", type=int, default=3, help="Number of repetitions (min 3).")
    parser.add_argument("--batch-size", type=int, default=1000, help="Bulk insert batch size.")
    parser.add_argument("--read-ops", type=int, default=1000, help="Read by key operations per run.")
    parser.add_argument("--query-ops", type=int, default=200, help="Filter/agg query ops per run.")
    parser.add_argument("--update-ops", type=int, default=1000, help="Update ops per run.")
    parser.add_argument("--limit", type=int, default=None, help="Optional record limit for quick test.")
    parser.add_argument("--seed", type=int, default=42, help="Random seed.")
    args = parser.parse_args()

    records = load_dataset(Path(args.dataset), limit=args.limit)
    print(f"Loaded {len(records):,} records from {args.dataset}")

    client = RavenDBClient(args.url, args.db)
    all_raw: list[dict[str, Any]] = []
    all_stats: list[dict[str, Any]] = []

    for run_idx in range(1, args.runs + 1):
        print(f"\n--- Run {run_idx}/{args.runs} ---")
        raw_rows, db_info = run_single_iteration(
            client=client,
            records=records,
            run_idx=run_idx,
            batch_size=args.batch_size,
            read_ops=args.read_ops,
            query_ops=args.query_ops,
            update_ops=args.update_ops,
            seed=args.seed,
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

    summary_rows = aggregate_runs(all_raw)
    results_dir = root_dir / "results"
    write_csv(results_dir / "ravendb_raw_runs.csv", all_raw)
    write_csv(results_dir / "ravendb_summary.csv", summary_rows)
    write_csv(results_dir / "ravendb_storage_stats.csv", all_stats)

    print("\n=== Summary (Mean +/- StdDev) ===")
    for s in summary_rows:
        print(
            f"{s['operation']:<18} | throughput={s['throughput_ops_s_mean']} +/- {s['throughput_ops_s_std']} ops/s | "
            f"avg={s['avg_latency_ms_mean']} +/- {s['avg_latency_ms_std']} ms"
        )
    print(f"\nSaved CSV results to: {results_dir}")


if __name__ == "__main__":
    main()
