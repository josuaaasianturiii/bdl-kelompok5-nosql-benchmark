"""Plot RavenDB benchmark results (300 DPI) for Laporan and JICSA Paper."""

from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd


def main() -> None:
    root_dir = Path(__file__).resolve().parent.parent
    summary_path = root_dir / "results" / "ravendb_summary.csv"
    df = pd.read_csv(summary_path)

    fig, axes = plt.subplots(1, 2, figsize=(11, 4.5), dpi=300)

    # Throughput bar chart with StdDev error bars
    axes[0].bar(
        df["operation"],
        df["throughput_ops_s_mean"],
        yerr=df["throughput_ops_s_std"],
        capsize=4,
        color="#2b6cb0",
        edgecolor="#1a365d",
    )
    axes[0].set_title("RavenDB Throughput (Mean +/- SD)")
    axes[0].set_ylabel("Operations / second")
    axes[0].tick_params(axis="x", rotation=20)
    axes[0].grid(axis="y", linestyle="--", alpha=0.4)

    # Average vs p95 latency
    x = range(len(df))
    width = 0.35
    axes[1].bar(
        [i - width / 2 for i in x],
        df["avg_latency_ms_mean"],
        width=width,
        label="Avg Latency (ms)",
        color="#38a169",
    )
    axes[1].bar(
        [i + width / 2 for i in x],
        df["p95_latency_ms_mean"],
        width=width,
        label="p95 Latency (ms)",
        color="#dd6b20",
    )
    axes[1].set_xticks(list(x))
    axes[1].set_xticklabels(df["operation"], rotation=20)
    axes[1].set_title("RavenDB Latency (Avg vs p95)")
    axes[1].set_ylabel("Latency (ms)")
    axes[1].legend()
    axes[1].grid(axis="y", linestyle="--", alpha=0.4)

    plt.tight_layout()
    out_png = root_dir / "results" / "ravendb_benchmark_chart.png"
    plt.savefig(out_png, dpi=300)
    print(f"Saved chart -> {out_png}")


if __name__ == "__main__":
    main()
