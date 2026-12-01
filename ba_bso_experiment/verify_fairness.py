"""
AI-02 Fairness & Correctness Verification Script
Checks:
  1. All 5 benchmark functions return 0.0 at x* (D=30).
  2. Both BA and BSO execute EXACTLY 150,000 evaluations (neither more nor less).
  3. No NaN / Inf values; best_x stays strictly inside bounds.
  4. Convergence history is monotonically non-increasing and has 100 checkpoints.
  5. Reproducibility: same seed yields identical results.
"""

from __future__ import annotations

import numpy as np

from ba import run_ba
from benchmarks import BENCHMARKS, DEFAULT_DIM, SEEDS, clip_bounds
from bso import run_bso


def main() -> None:
    print("=== KIEM TRA CONG BANG THUC NGHIEM (AI-02) ===")
    assert len(SEEDS) == 30 and SEEDS[0] == 1 and SEEDS[-1] == 30

    # 1. Benchmark unit test
    for name, cfg in BENCHMARKS.items():
        x_star = np.full(DEFAULT_DIM, cfg["opt_val"], dtype=float)
        val = cfg["func"](x_star)
        assert abs(val) < 1e-12, f"{name} failed at x*: {val}"
    print("[PASS] 5/5 benchmark functions verified at x* (f(x*) = 0.0)")

    # 2. Run smoke test on Sphere and Rastrigin (seed=1)
    for fname in ["Sphere", "Rastrigin"]:
        cfg = BENCHMARKS[fname]
        low, high = cfg["bounds"]
        for algo_name, runner in [("BA", run_ba), ("BSO", run_bso)]:
            res = runner(cfg["func"], cfg["bounds"], dim=DEFAULT_DIM, seed=1)
            assert res["evaluations"] == 150_000, f"{algo_name} evals={res['evaluations']}"
            assert np.isfinite(res["best_value"]), f"{algo_name} non-finite best_value"
            assert np.all(res["best_x"] >= low) and np.all(res["best_x"] <= high), "Out of bounds"
            hist = res["history_best"]
            assert len(hist) == 100, f"Expected 100 checkpoints, got {len(hist)}"
            assert all(hist[i] >= hist[i + 1] - 1e-15 for i in range(len(hist) - 1)), "Non-monotonic"
            print(
                f"[PASS] {algo_name:<3} | {fname:<10} | evals={res['evaluations']} | "
                f"best={res['best_value']:.4e} | time={res['runtime_seconds']:.2f}s"
            )

    # 3. Reproducibility check (small budget 3,000 evals)
    cfg = BENCHMARKS["Ackley"]
    for algo_name, runner in [("BA", run_ba), ("BSO", run_bso)]:
        r1 = runner(cfg["func"], cfg["bounds"], dim=DEFAULT_DIM, seed=7, max_evals=3_000)
        r2 = runner(cfg["func"], cfg["bounds"], dim=DEFAULT_DIM, seed=7, max_evals=3_000)
        assert r1["best_value"] == r2["best_value"], f"{algo_name} not reproducible!"
    print("[PASS] Reproducibility confirmed for both BA and BSO (seed=7)")
    print("=== ALL AI-02 FAIRNESS CHECKS PASSED 100% ===")


if __name__ == "__main__":
    main()
