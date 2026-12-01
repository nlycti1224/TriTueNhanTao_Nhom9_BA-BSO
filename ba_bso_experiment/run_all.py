"""
Run full BA vs BSO benchmark experiment (AI-05):
  - 2 algorithms: BA, BSO
  - 5 benchmark functions: Sphere, Rosenbrock, Rastrigin, Ackley, Griewank (D = 30)
  - 30 independent seeds: 1..30 (total 300 runs, 150,000 evaluations each)

Outputs saved to `results/`:
  - results_raw.csv           (300 rows)
  - convergence_history.csv   (mean & median best_value at 100 eval checkpoints)
  - env_info.txt              (hardware, OS, Python & library versions)
"""

from __future__ import annotations

import os

# Avoid thread oversubscription on small (30x30) K-means matrices
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")
os.environ.setdefault("LOKY_MAX_CPU_COUNT", "1")

import platform
import subprocess
import sys
import time
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path
from typing import Dict, List, Tuple

import matplotlib
import numpy as np
import pandas as pd
import scipy
import sklearn

from ba import BA_DEFAULT_PARAMS, run_ba
from benchmarks import BENCHMARKS, DEFAULT_DIM, SEEDS
from bso import BSO_DEFAULT_PARAMS, run_bso

BASE_DIR = Path(__file__).resolve().parent
RESULTS_DIR = BASE_DIR / "results"


def _run_single_task(task: Tuple[str, str, int]) -> Dict[str, object]:
    algo_name, func_name, seed = task
    cfg = BENCHMARKS[func_name]
    if algo_name == "BA":
        res = run_ba(cfg["func"], cfg["bounds"], dim=DEFAULT_DIM, seed=seed)
    else:
        res = run_bso(cfg["func"], cfg["bounds"], dim=DEFAULT_DIM, seed=seed)

    return {
        "algorithm": algo_name,
        "function": func_name,
        "dimension": DEFAULT_DIM,
        "seed": seed,
        "evaluations": res["evaluations"],
        "best_value": res["best_value"],
        "runtime_seconds": res["runtime_seconds"],
        "configuration": res["config"],
        "history_evals": res["history_evals"],
        "history_best": res["history_best"],
    }


def collect_env_info(total_wall_seconds: float, n_workers: int) -> str:
    cpu_name = platform.processor()
    ram_gb = "Unknown"
    try:
        out = subprocess.check_output(
            [
                "powershell",
                "-NoProfile",
                "-Command",
                "(Get-CimInstance Win32_Processor | Select-Object -First 1 -ExpandProperty Name)",
            ],
            text=True,
            timeout=10,
        ).strip()
        if out:
            cpu_name = out
    except Exception:
        pass

    try:
        out_ram = subprocess.check_output(
            [
                "powershell",
                "-NoProfile",
                "-Command",
                "[math]::Round((Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB, 2)",
            ],
            text=True,
            timeout=10,
        ).strip()
        if out_ram:
            ram_gb = f"{out_ram} GB"
    except Exception:
        pass

    lines = [
        "=== MOI TRUONG THUC NGHIEM BA vs BSO (NHOM 9 - 75DCTT26) ===",
        f"OS: {platform.platform()}",
        f"CPU: {cpu_name} ({os.cpu_count()} logical processors)",
        f"RAM: {ram_gb}",
        f"Python: {sys.version.split()[0]}",
        f"NumPy: {np.__version__}",
        f"Scikit-learn: {sklearn.__version__}",
        f"Pandas: {pd.__version__}",
        f"SciPy: {scipy.__version__}",
        f"Matplotlib: {matplotlib.__version__}",
        f"Parallel workers: {n_workers} (OMP_NUM_THREADS=1)",
        f"Total wall-clock time (300 runs): {total_wall_seconds:.2f} s",
        "",
        "=== CAU HINH THAM SO CHOT ===",
        f"Dimension D = {DEFAULT_DIM}, Seeds R = {len(SEEDS)} ({SEEDS[0]}..{SEEDS[-1]})",
        f"BA params: {BA_DEFAULT_PARAMS}",
        f"BSO params: {BSO_DEFAULT_PARAMS}",
    ]
    return "\n".join(lines) + "\n"


def main() -> None:
    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
    t0 = time.perf_counter()

    tasks: List[Tuple[str, str, int]] = []
    for func_name in BENCHMARKS.keys():
        for algo_name in ["BA", "BSO"]:
            for seed in SEEDS:
                tasks.append((algo_name, func_name, seed))

    n_workers = min(4, os.cpu_count() or 2)
    print(f"Starting {len(tasks)} runs across {n_workers} worker processes...", flush=True)

    raw_rows: List[Dict[str, object]] = []
    # (algo, func) -> list of history_best arrays (each len 100)
    hist_map: Dict[Tuple[str, str], List[List[float]]] = {}
    eval_checkpoints: List[int] = []

    completed = 0
    with ProcessPoolExecutor(max_workers=n_workers) as executor:
        futures = {executor.submit(_run_single_task, t): t for t in tasks}
        for fut in as_completed(futures):
            r = fut.result()
            completed += 1
            raw_rows.append(
                {
                    "algorithm": r["algorithm"],
                    "function": r["function"],
                    "dimension": r["dimension"],
                    "seed": r["seed"],
                    "evaluations": r["evaluations"],
                    "best_value": r["best_value"],
                    "runtime_seconds": round(float(r["runtime_seconds"]), 4),
                    "configuration": r["configuration"],
                }
            )
            key = (str(r["algorithm"]), str(r["function"]))
            hist_map.setdefault(key, []).append(list(r["history_best"]))
            if not eval_checkpoints:
                eval_checkpoints = list(r["history_evals"])

            if completed % 30 == 0 or completed == len(tasks):
                elapsed = time.perf_counter() - t0
                print(
                    f"  Progress: {completed:3d}/{len(tasks)} runs done ({elapsed:.1f}s elapsed)",
                    flush=True,
                )

    # Sort raw rows deterministically
    func_order = {name: idx for idx, name in enumerate(BENCHMARKS.keys())}
    algo_order = {"BA": 0, "BSO": 1}
    raw_df = pd.DataFrame(raw_rows)
    raw_df["_fo"] = raw_df["function"].map(func_order)
    raw_df["_ao"] = raw_df["algorithm"].map(algo_order)
    raw_df = raw_df.sort_values(["_fo", "_ao", "seed"]).drop(columns=["_fo", "_ao"]).reset_index(drop=True)

    raw_csv = RESULTS_DIR / "results_raw.csv"
    raw_df.to_csv(raw_csv, index=False, encoding="utf-8")

    # Build convergence_history.csv
    conv_rows: List[Dict[str, object]] = []
    for func_name in BENCHMARKS.keys():
        for algo_name in ["BA", "BSO"]:
            arr = np.array(hist_map[(algo_name, func_name)], dtype=float)  # (30, 100)
            mean_curve = np.mean(arr, axis=0)
            std_curve = np.std(arr, axis=0, ddof=1)
            med_curve = np.median(arr, axis=0)
            for idx, ev in enumerate(eval_checkpoints):
                conv_rows.append(
                    {
                        "algorithm": algo_name,
                        "function": func_name,
                        "evaluations": int(ev),
                        "mean_best_value": float(mean_curve[idx]),
                        "std_best_value": float(std_curve[idx]),
                        "median_best_value": float(med_curve[idx]),
                    }
                )

    conv_df = pd.DataFrame(conv_rows)
    conv_csv = RESULTS_DIR / "convergence_history.csv"
    conv_df.to_csv(conv_csv, index=False, encoding="utf-8")

    total_wall = time.perf_counter() - t0
    env_txt = RESULTS_DIR / "env_info.txt"
    env_txt.write_text(collect_env_info(total_wall, n_workers), encoding="utf-8")

    print(f"\nDONE! Saved:\n  - {raw_csv} ({len(raw_df)} rows)\n  - {conv_csv} ({len(conv_df)} rows)\n  - {env_txt}")
    print(f"Total wall-clock time: {total_wall:.2f}s")


if __name__ == "__main__":
    main()
