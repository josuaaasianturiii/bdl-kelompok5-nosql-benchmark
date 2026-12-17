"""Grafik hasil benchmark Firestore + perbandingan RavenDB vs Firestore (300 DPI).

Menghasilkan:
  results/firestore_benchmark_chart.png   (format sama dengan grafik RavenDB Josua)
  results/comparison_benchmark_chart.png  (RavenDB vs Firestore, Mean +/- SD)

Cara pakai:
    python scripts/plot_comparison.py
"""

from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

COLORS = {"RavenDB": "#257de0", "Firebase Firestore": "#f47230"}
TEXT = "#191919"
GRID = "#d9d9d9"


def style_axis(ax) -> None:
    ax.grid(axis="y", color=GRID, linewidth=0.6)
    ax.set_axisbelow(True)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.tick_params(colors=TEXT, labelsize=8)


def single_chart(df: pd.DataFrame, title: str, color: str, out_png: Path) -> None:
    """Sama seperti plot_results.py milik RavenDB: throughput + latency avg vs p95."""
    fig, axes = plt.subplots(1, 2, figsize=(11, 4.5), dpi=300)
    x = np.arange(len(df))

    axes[0].bar(x, df["throughput_ops_s_mean"], yerr=df["throughput_ops_s_std"],
                capsize=4, color=color, width=0.6)
    axes[0].set_title(f"{title} Throughput (Mean +/- SD)")
    axes[0].set_ylabel("Operations / second (skala log)")
    axes[0].set_yscale("log")

    w = 0.35
    axes[1].bar(x - w / 2, df["avg_latency_ms_mean"], width=w, yerr=df["avg_latency_ms_std"],
                capsize=3, label="Avg Latency (ms)", color="#00b894")
    axes[1].bar(x + w / 2, df["p95_latency_ms_mean"], width=w, yerr=df["p95_latency_ms_std"],
                capsize=3, label="p95 Latency (ms)", color="#f2a600")
    axes[1].set_title(f"{title} Latency (Avg vs p95)")
    axes[1].set_ylabel("Latency (ms, skala log)")
    axes[1].set_yscale("log")
    axes[1].legend(frameon=False, fontsize=8)

    for ax in axes:
        ax.set_xticks(x)
        ax.set_xticklabels(df["operation"], rotation=20)
        style_axis(ax)
    plt.tight_layout()
    plt.savefig(out_png, dpi=300)
    plt.close(fig)
    print(f"Saved chart -> {out_png}")


def comparison_chart(frames: dict[str, pd.DataFrame], out_png: Path) -> None:
    """Small multiples: satu panel per metrik, satu sumbu per panel (tanpa dual-axis)."""
    metrics = [
        ("throughput_ops_s", "Throughput (ops/s, skala log)", True),
        ("avg_latency_ms", "Rata-rata latensi (ms, skala log)", True),
        ("p95_latency_ms", "Latensi p95 (ms, skala log)", True),
        ("p99_latency_ms", "Latensi p99 (ms, skala log)", True),
    ]
    all_ops = list(next(iter(frames.values()))["operation"])
    # Latensi bulk_insert diukur per batch (ukuran batch RavenDB dan Firestore berbeda),
    # jadi panel latensi hanya memuat operasi per-dokumen agar perbandingannya setara.
    per_doc_ops = [o for o in all_ops if o != "bulk_insert"]
    w = 0.38

    fig, axes = plt.subplots(1, 4, figsize=(16, 4.4), dpi=300)
    for ax, (m, label, log) in zip(axes, metrics):
        ops = all_ops if m == "throughput_ops_s" else per_doc_ops
        x = np.arange(len(ops))
        for i, (name, df) in enumerate(frames.items()):
            d = df.set_index("operation").loc[ops]
            mean, sd = d[f"{m}_mean"].to_numpy(), d[f"{m}_std"].to_numpy()
            yerr = np.vstack([np.minimum(sd, mean * 0.999), sd])  # error bar tidak turun di bawah 0
            ax.bar(x + (i - 0.5) * w, mean, width=w, yerr=yerr,
                   capsize=3, color=COLORS[name], label=name,
                   edgecolor="white", linewidth=1)
        ax.set_title(label, fontsize=10, color=TEXT)
        ax.set_xticks(x)
        ax.set_xticklabels(ops, rotation=25, ha="right")
        if log:
            ax.set_yscale("log")
        style_axis(ax)
    axes[0].legend(frameon=False, fontsize=8, loc="upper right")
    fig.suptitle("RavenDB vs Firebase Firestore - 100.000 dokumen, Mean +/- SD (3 run)",
                 fontsize=11, color=TEXT)
    plt.tight_layout()
    plt.savefig(out_png, dpi=300)
    plt.close(fig)
    print(f"Saved chart -> {out_png}")


def main() -> None:
    results = Path(__file__).resolve().parent.parent / "results"
    fs = pd.read_csv(results / "firestore_summary.csv")
    single_chart(fs, "Firebase Firestore", COLORS["Firebase Firestore"],
                 results / "firestore_benchmark_chart.png")

    rv_path = results / "ravendb_summary.csv"
    if rv_path.exists():
        rv = pd.read_csv(rv_path)
        comparison_chart({"RavenDB": rv, "Firebase Firestore": fs},
                         results / "comparison_benchmark_chart.png")


if __name__ == "__main__":
    main()
