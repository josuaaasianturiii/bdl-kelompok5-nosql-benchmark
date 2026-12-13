"""Generate a 100,000-record AI-relevant JSONL dataset for NoSQL benchmarking."""

import argparse
import json
import random
from datetime import datetime, timedelta, timezone
from pathlib import Path

CATEGORIES = [
    "natural-language-processing",
    "computer-vision",
    "retrieval-augmented-generation",
    "knowledge-graph",
    "reinforcement-learning",
    "database-systems",
]

TOPICS = [
    "transformer attention optimization",
    "semantic search with dense embeddings",
    "distributed document indexing",
    "academic chatbot retrieval pipeline",
    "real-time feature serving latency",
    "multi-hop reasoning over entity graphs",
    "agent memory compression strategies",
    "hybrid lexical and vector ranking",
]

SOURCES = ["arxiv", "jicsa", "ieee", "acm", "del-repo"]


def build_record(idx: int, rng: random.Random, base_time: datetime) -> dict:
    """Build a single deterministic AI document record."""
    category = CATEGORIES[idx % len(CATEGORIES)]
    topic = TOPICS[idx % len(TOPICS)]
    source = SOURCES[idx % len(SOURCES)]
    created_at = (base_time + timedelta(seconds=idx * 17)).isoformat()
    token_count = rng.randint(64, 1024)
    score = round(rng.uniform(0.10, 0.99), 4)

    # Compact 16-dim normalized-like vector so file size stays manageable for 100k rows
    # while still representing AI embedding metadata.
    embedding = [round(rng.uniform(-1.0, 1.0), 4) for _ in range(16)]

    return {
        "doc_id": f"doc_{idx:06d}",
        "title": f"Study {idx}: {topic.title()} in {category}",
        "content": (
            f"Document {idx} discusses {topic} within the domain of {category}. "
            f"It evaluates throughput, tail latency, and retrieval quality for AI pipelines "
            f"sourced from {source}."
        ),
        "category": category,
        "source": source,
        "token_count": token_count,
        "relevance_score": score,
        "is_verified": (idx % 3 == 0),
        "tags": [category, source, f"batch_{idx // 10000}"],
        "created_at": created_at,
        "embedding": embedding,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate benchmark dataset (JSONL).")
    parser.add_argument("--count", type=int, default=100_000, help="Number of records.")
    parser.add_argument(
        "--output",
        type=str,
        default=str(Path(__file__).resolve().parent.parent / "dataset" / "ai_docs_100k.jsonl"),
        help="Output JSONL path.",
    )
    parser.add_argument("--seed", type=int, default=42, help="Random seed.")
    args = parser.parse_args()

    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    rng = random.Random(args.seed)
    base_time = datetime(2026, 1, 1, tzinfo=timezone.utc)

    with out_path.open("w", encoding="utf-8") as f:
        for idx in range(args.count):
            record = build_record(idx, rng, base_time)
            f.write(json.dumps(record, ensure_ascii=False) + "\n")

    size_mb = out_path.stat().st_size / (1024 * 1024)
    print(f"Generated {args.count:,} records -> {out_path} ({size_mb:.2f} MB)")


if __name__ == "__main__":
    main()
