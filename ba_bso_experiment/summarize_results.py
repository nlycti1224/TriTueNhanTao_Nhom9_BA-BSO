"""
Summarize raw 300-run experiment results (AI-06):
  - Computes Best, Mean, Std, Median, IQR, SR(eps=1e-2), Mean Runtime (s)
  - Computes paired Wilcoxon signed-rank test (BA vs BSO across seeds 1..30)
  - Exports:
      results/summary_table_3_3.csv
      results/Bang_3_3_ThongKe.xlsx
      results/PhuLuc_MaNguon.md
"""

from __future__ import annotations

from pathlib import Path
from typing import Dict, List

import numpy as np
import pandas as pd
from scipy.stats import wilcoxon

from benchmarks import BENCHMARKS

BASE_DIR = Path(__file__).resolve().parent
RESULTS_DIR = BASE_DIR / "results"
SR_EPSILON = 1e-2  # Pre-declared threshold for Success Rate SR(eps)


def fmt_sci(val: float) -> str:
    if val == 0.0:
        return "0.00e+00"
    if abs(val) >= 1e-2 and abs(val) < 1e4:
        return f"{val:.4f}"
    return f"{val:.2e}"


def main() -> None:
    raw_path = RESULTS_DIR / "results_raw.csv"
    df = pd.read_csv(raw_path)

    rows: List[Dict[str, object]] = []
    wilcoxon_rows: List[Dict[str, object]] = []

    for func_name in BENCHMARKS.keys():
        sub_f = df[df["function"] == func_name]
        ba_vals = sub_f[sub_f["algorithm"] == "BA"].sort_values("seed")["best_value"].to_numpy()
        bso_vals = sub_f[sub_f["algorithm"] == "BSO"].sort_values("seed")["best_value"].to_numpy()

        # Paired Wilcoxon signed-rank test
        if np.allclose(ba_vals, bso_vals):
            w_stat, p_val = 0.0, 1.0
        else:
            res_w = wilcoxon(ba_vals, bso_vals, alternative="two-sided")
            w_stat, p_val = float(res_w.statistic), float(res_w.pvalue)

        winner = "BSO" if np.mean(bso_vals) < np.mean(ba_vals) else "BA"
        sig = "Có ý nghĩa (p < 0.05)" if p_val < 0.05 else "Không khác biệt rõ (p >= 0.05)"

        wilcoxon_rows.append(
            {
                "Hàm kiểm thử": func_name,
                "Mean BA": float(np.mean(ba_vals)),
                "Mean BSO": float(np.mean(bso_vals)),
                "Wilcoxon W": w_stat,
                "p-value": p_val,
                "Kết luận (α=0.05)": f"{winner} tốt hơn — {sig}",
            }
        )

        for algo in ["BA", "BSO"]:
            sub = sub_f[sub_f["algorithm"] == algo]
            vals = sub["best_value"].to_numpy(dtype=float)
            times = sub["runtime_seconds"].to_numpy(dtype=float)

            best_v = float(np.min(vals))
            mean_v = float(np.mean(vals))
            std_v = float(np.std(vals, ddof=1))
            med_v = float(np.median(vals))
            q75, q25 = np.percentile(vals, [75, 25])
            iqr_v = float(q75 - q25)
            sr_pct = float(100.0 * np.mean(vals <= SR_EPSILON))
            mean_rt = float(np.mean(times))

            rows.append(
                {
                    "Hàm kiểm thử": func_name,
                    "Thuật toán": algo,
                    "Best": best_v,
                    "Mean": mean_v,
                    "Std": std_v,
                    "Mean ± Std": f"{fmt_sci(mean_v)} ± {fmt_sci(std_v)}",
                    "Median": med_v,
                    "IQR": iqr_v,
                    f"SR (ε={SR_EPSILON:g}) %": round(sr_pct, 2),
                    "Mean Runtime (s)": round(mean_rt, 3),
                    "p-value (Wilcoxon)": p_val,
                }
            )

    summary_df = pd.DataFrame(rows)
    wilcoxon_df = pd.DataFrame(wilcoxon_rows)

    csv_out = RESULTS_DIR / "summary_table_3_3.csv"
    summary_df.to_csv(csv_out, index=False, encoding="utf-8-sig")

    wil_csv = RESULTS_DIR / "wilcoxon_tests.csv"
    wilcoxon_df.to_csv(wil_csv, index=False, encoding="utf-8-sig")

    xlsx_out = RESULTS_DIR / "Bang_3_3_ThongKe.xlsx"
    with pd.ExcelWriter(xlsx_out, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Bang_3_3_ThongKe", index=False)
        wilcoxon_df.to_excel(writer, sheet_name="KiemDinh_Wilcoxon", index=False)
        df.to_excel(writer, sheet_name="DuLieuTho_300Luot", index=False)

    # Compile clean Appendix Source Code markdown (AI-06)
    appendix_files = ["benchmarks.py", "ba.py", "bso.py", "run_all.py", "summarize_results.py"]
    md_parts = [
        "# PHỤ LỤC MÃ NGUỒN THỰC NGHIỆM BA VÀ BSO (NHÓM 9 - 75DCTT26)\n",
        "Toàn bộ mã nguồn Python dùng để chạy 300 lượt thực nghiệm chuẩn (D=30, N=30, R=30, 150.000 evaluations).\n",
    ]
    for idx, fname in enumerate(appendix_files, 1):
        fpath = BASE_DIR / fname
        if fpath.exists():
            code = fpath.read_text(encoding="utf-8").strip()
            md_parts.append(f"## Phụ lục {idx}. Tập tin `{fname}`\n\n```python\n{code}\n```\n")
    env_file = RESULTS_DIR / "env_info.txt"
    if env_file.exists():
        md_parts.append(f"## Phụ lục {len(appendix_files) + 1}. Thông tin môi trường chạy (`env_info.txt`)\n\n```text\n{env_file.read_text(encoding='utf-8').strip()}\n```\n")

    app_out = RESULTS_DIR / "PhuLuc_MaNguon.md"
    app_out.write_text("\n".join(md_parts), encoding="utf-8")

    print("=== BANG 3.3 TONG HOP KET QUA THUC NGHIEM (R=30, D=30, 150.000 EVALS) ===")
    print(summary_df[["Hàm kiểm thử", "Thuật toán", "Best", "Mean ± Std", "Median", f"SR (ε={SR_EPSILON:g}) %", "Mean Runtime (s)"]].to_string(index=False))
    print("\n=== KIEM DINH WILCOXON SIGNED-RANK (PAIRED SEEDS 1..30) ===")
    print(wilcoxon_df.to_string(index=False))
    print(f"\nSaved:\n  - {csv_out}\n  - {wil_csv}\n  - {xlsx_out}\n  - {app_out}")


if __name__ == "__main__":
    main()
