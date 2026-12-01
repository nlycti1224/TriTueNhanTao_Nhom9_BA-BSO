"""
Generate 6 publication-grade 300-DPI charts from real CSV results (AI-08):
  - figures/Hinh_3_1_Convergence_Sphere.png
  - figures/Hinh_3_2_Convergence_Rosenbrock.png
  - figures/Hinh_3_3_Convergence_Rastrigin.png
  - figures/Hinh_3_4_Convergence_Ackley.png
  - figures/Hinh_3_5_Convergence_Griewank.png
  - figures/Hinh_3_6_Boxplot_BA_vs_BSO.png
  - figures/Hinh_3_7_Runtime_BA_vs_BSO.png (bonus summary chart)
"""

from __future__ import annotations

from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

from benchmarks import BENCHMARKS

BASE_DIR = Path(__file__).resolve().parent
RESULTS_DIR = BASE_DIR / "results"
FIG_DIR = BASE_DIR / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)

plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.unicode_minus"] = False

COLOR_BA = "#1d4ed8"   # Blue
COLOR_BSO = "#ea580c"  # Orange-red


def plot_convergence_curves(conv_df: pd.DataFrame) -> None:
    func_list = list(BENCHMARKS.keys())
    for idx, fname in enumerate(func_list, 1):
        fig, ax = plt.subplots(figsize=(7.8, 4.7), dpi=300)
        sub = conv_df[conv_df["function"] == fname]

        for algo, color, ls, marker in [
            ("BA", COLOR_BA, "-", "o"),
            ("BSO", COLOR_BSO, "--", "s"),
        ]:
            s = sub[sub["algorithm"] == algo].sort_values("evaluations")
            x = s["evaluations"].to_numpy()
            y_mean = np.maximum(s["mean_best_value"].to_numpy(), 1e-16)
            y_med = np.maximum(s["median_best_value"].to_numpy(), 1e-16)

            ax.plot(
                x, y_mean,
                color=color, linestyle=ls, linewidth=2.3,
                marker=marker, markevery=10, markersize=5.0,
                label=f"{algo} (Trung bình 30 lần chạy)",
            )
            ax.plot(
                x, y_med,
                color=color, linestyle=":", linewidth=1.3, alpha=0.65,
                label=f"{algo} (Trung vị)",
            )

        ax.set_yscale("log")
        ax.set_xlim(0, 152_000)
        ax.set_xlabel("Số lần đánh giá hàm mục tiêu (Evaluations)", fontsize=10, fontweight="bold")
        ax.set_ylabel("Giá trị hàm mục tiêu tốt nhất (Thang Log)", fontsize=10, fontweight="bold")
        ax.set_title(
            f"Hình 3.{idx}. Đường cong hội tụ trung bình BA và BSO trên hàm {fname} (D = 30, R = 30)",
            fontsize=10.8, fontweight="bold", pad=10, color="#0f172a",
        )
        ax.grid(True, which="both", linestyle="--", alpha=0.35)
        ax.legend(loc="best", fontsize=8.6, framealpha=0.95)
        plt.tight_layout()
        out_path = FIG_DIR / f"Hinh_3_{idx}_Convergence_{fname}.png"
        plt.savefig(out_path, dpi=300)
        plt.close(fig)
        print(f"Saved {out_path.name}")


def plot_boxplot(raw_df: pd.DataFrame) -> None:
    func_list = list(BENCHMARKS.keys())
    fig, axes = plt.subplots(1, 5, figsize=(14.5, 4.4), dpi=300)
    fig.suptitle(
        "Hình 3.6. Biểu đồ Boxplot so sánh phân bố giá trị tốt nhất qua R = 30 lần chạy (BA vs BSO)",
        fontsize=12, fontweight="bold", y=0.99, color="#0f172a",
    )

    for ax, fname in zip(axes, func_list):
        sub = raw_df[raw_df["function"] == fname]
        ba_vals = np.maximum(sub[sub["algorithm"] == "BA"]["best_value"].to_numpy(), 1e-16)
        bso_vals = np.maximum(sub[sub["algorithm"] == "BSO"]["best_value"].to_numpy(), 1e-16)

        bp = ax.boxplot(
            [ba_vals, bso_vals],
            tick_labels=["BA", "BSO"],
            patch_artist=True,
            widths=0.52,
            medianprops=dict(color="#111827", linewidth=1.8),
            flierprops=dict(marker="o", markersize=4, alpha=0.6),
        )
        for patch, color in zip(bp["boxes"], ["#93c5fd", "#fdba74"]):
            patch.set_facecolor(color)
            patch.set_edgecolor("#1e293b")
            patch.set_linewidth(1.1)

        ax.set_yscale("log")
        ax.set_title(fname, fontsize=10.5, fontweight="bold", color="#1e293b")
        ax.grid(True, axis="y", which="both", linestyle="--", alpha=0.35)
        if fname == "Sphere":
            ax.set_ylabel("Giá trị tốt nhất f(x*) (Thang Log)", fontsize=9.5, fontweight="bold")

    plt.tight_layout(rect=[0, 0, 1, 0.93])
    out_path = FIG_DIR / "Hinh_3_6_Boxplot_BA_vs_BSO.png"
    plt.savefig(out_path, dpi=300)
    plt.close(fig)
    print(f"Saved {out_path.name}")


def plot_runtime(raw_df: pd.DataFrame) -> None:
    func_list = list(BENCHMARKS.keys())
    ba_means, ba_stds, bso_means, bso_stds = [], [], [], []
    for fname in func_list:
        sub = raw_df[raw_df["function"] == fname]
        ba_t = sub[sub["algorithm"] == "BA"]["runtime_seconds"].to_numpy()
        bso_t = sub[sub["algorithm"] == "BSO"]["runtime_seconds"].to_numpy()
        ba_means.append(ba_t.mean())
        ba_stds.append(ba_t.std(ddof=1))
        bso_means.append(bso_t.mean())
        bso_stds.append(bso_t.std(ddof=1))

    x = np.arange(len(func_list))
    w = 0.36
    fig, ax = plt.subplots(figsize=(8.2, 4.5), dpi=300)
    b1 = ax.bar(x - w / 2, ba_means, w, yerr=ba_stds, capsize=4, label="BA", color=COLOR_BA, alpha=0.88)
    b2 = ax.bar(x + w / 2, bso_means, w, yerr=bso_stds, capsize=4, label="BSO", color=COLOR_BSO, alpha=0.88)

    for bars, errs in [(b1, ba_stds), (b2, bso_stds)]:
        for bar, err in zip(bars, errs):
            h = bar.get_height()
            ax.text(bar.get_x() + bar.get_width() / 2, h + err + 0.35, f"{h:.2f}s", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.set_ylim(0, max(m + s for m, s in zip(bso_means, bso_stds)) + 3.0)

    ax.set_xticks(x)
    ax.set_xticklabels(func_list, fontsize=9.8, fontweight="bold")
    ax.set_ylabel("Thời gian thực thi trung bình (giây / lượt)", fontsize=9.8, fontweight="bold")
    ax.set_title("So sánh thời gian chạy trung bình (150.000 evaluations) giữa BA và BSO", fontsize=11, fontweight="bold", pad=10)
    ax.grid(True, axis="y", linestyle="--", alpha=0.35)
    ax.legend(fontsize=9.5)
    plt.tight_layout()
    out_path = FIG_DIR / "Hinh_3_7_Runtime_BA_vs_BSO.png"
    plt.savefig(out_path, dpi=300)
    plt.close(fig)
    print(f"Saved {out_path.name}")


def main() -> None:
    conv_df = pd.read_csv(RESULTS_DIR / "convergence_history.csv")
    raw_df = pd.read_csv(RESULTS_DIR / "results_raw.csv")
    plot_convergence_curves(conv_df)
    plot_boxplot(raw_df)
    plot_runtime(raw_df)
    print("All AI-08 charts generated successfully!")


if __name__ == "__main__":
    main()
