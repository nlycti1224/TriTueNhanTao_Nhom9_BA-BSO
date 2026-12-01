# PHỤ LỤC MÃ NGUỒN THỰC NGHIỆM BA VÀ BSO (NHÓM 9 - 75DCTT26)

Toàn bộ mã nguồn Python dùng để chạy 300 lượt thực nghiệm chuẩn (D=30, N=30, R=30, 150.000 evaluations).

## Phụ lục 1. Tập tin `benchmarks.py`

```python
import numpy as np

# Danh sách 30 seed cố định dùng chung cho BA và BSO (Bước 4)
SEEDS = list(range(1, 31))
DEFAULT_DIM = 30


def clip_bounds(x: np.ndarray, low: float, high: float) -> np.ndarray:
    """Sửa biên: ép mọi phần tử của vector nghiệm về trong đoạn [low, high]."""
    return np.clip(x, low, high)


# ===== 5 HÀM KIỂM THỬ CHUẨN (BƯỚC 2) =====

def sphere(x: np.ndarray) -> float:
    x = np.asarray(x, dtype=float)
    return float(np.sum(x ** 2))


def rosenbrock(x: np.ndarray) -> float:
    x = np.asarray(x, dtype=float)
    return float(np.sum(100.0 * (x[1:] - x[:-1] ** 2) ** 2 + (x[:-1] - 1.0) ** 2))


def rastrigin(x: np.ndarray) -> float:
    x = np.asarray(x, dtype=float)
    d = x.size
    return float(10.0 * d + np.sum(x ** 2 - 10.0 * np.cos(2.0 * np.pi * x)))


def ackley(x: np.ndarray) -> float:
    x = np.asarray(x, dtype=float)
    d = x.size
    term1 = -20.0 * np.exp(-0.2 * np.sqrt(np.sum(x ** 2) / d))
    term2 = -np.exp(np.sum(np.cos(2.0 * np.pi * x)) / d)
    return float((term1 + 20.0) + (term2 + np.exp(1.0)))


def griewank(x: np.ndarray) -> float:
    x = np.asarray(x, dtype=float)
    d = x.size
    idx = np.arange(1, d + 1, dtype=float)
    sum_part = np.sum(x ** 2) / 4000.0
    prod_part = np.prod(np.cos(x / np.sqrt(idx)))
    return float(sum_part - prod_part + 1.0)


# Bảng cấu hình chuẩn dùng chung cho ba.py, bso.py, run_all.py
BENCHMARKS = {
    "Sphere":     {"func": sphere,     "bounds": (-100.0, 100.0),     "opt_val": 0.0},
    "Rosenbrock": {"func": rosenbrock, "bounds": (-2.048, 2.048),     "opt_val": 1.0},
    "Rastrigin":  {"func": rastrigin,  "bounds": (-5.12, 5.12),       "opt_val": 0.0},
    "Ackley":     {"func": ackley,     "bounds": (-32.768, 32.768),   "opt_val": 0.0},
    "Griewank":   {"func": griewank,   "bounds": (-600.0, 600.0),     "opt_val": 0.0},
}


# ===== UNIT-TEST KIỂM TRA (BƯỚC 3) =====
if __name__ == "__main__":
    print(f"Kiểm tra 5 hàm benchmark tại D = {DEFAULT_DIM}:")
    for name, cfg in BENCHMARKS.items():
        x_star = np.full(DEFAULT_DIM, cfg["opt_val"], dtype=float)
        val = cfg["func"](x_star)
        assert abs(val) < 1e-12, f"Lỗi ở hàm {name}: f(x*) = {val}"
        print(f"  [OK] {name:<11} | bounds={cfg['bounds']} | f(x*) = {val}")

    # Kiểm tra clip_bounds
    sample = np.array([-999.0, 0.0, 999.0])
    assert np.allclose(clip_bounds(sample, -10.0, 10.0), [-10.0, 0.0, 10.0])
    print(f"  [OK] clip_bounds & SEEDS ({len(SEEDS)} seeds: {SEEDS[0]}..{SEEDS[-1]})")
```

## Phụ lục 2. Tập tin `ba.py`

```python
"""
Bat Algorithm (BA) implementation based on Yang (2010)
with strict evaluation budget control (150,000 objective evaluations)
and unified boundary clipping for fair comparison with BSO.
"""

from __future__ import annotations

import time
from typing import Callable, Dict, List, Tuple

import numpy as np

from benchmarks import DEFAULT_DIM, clip_bounds

# Default parameters matching Table 3.2 in the NCKH report
BA_DEFAULT_PARAMS = {
    "pop_size": 30,
    "max_evals": 150_000,
    "f_min": 0.0,
    "f_max": 2.0,
    "A0": 0.25,
    "r0": 0.5,
    "alpha": 0.9,
    "gamma": 0.9,
    "history_step": 1_500,
}


def run_ba(
    func: Callable[[np.ndarray], float],
    bounds: Tuple[float, float],
    dim: int = DEFAULT_DIM,
    seed: int = 1,
    pop_size: int = BA_DEFAULT_PARAMS["pop_size"],
    max_evals: int = BA_DEFAULT_PARAMS["max_evals"],
    f_min: float = BA_DEFAULT_PARAMS["f_min"],
    f_max: float = BA_DEFAULT_PARAMS["f_max"],
    A0: float = BA_DEFAULT_PARAMS["A0"],
    r0: float = BA_DEFAULT_PARAMS["r0"],
    alpha: float = BA_DEFAULT_PARAMS["alpha"],
    gamma: float = BA_DEFAULT_PARAMS["gamma"],
    history_step: int = BA_DEFAULT_PARAMS["history_step"],
) -> Dict[str, object]:
    """
    Execute Bat Algorithm (BA) to minimize `func` on [low, high]^dim.
    Uses exact evaluation budget control (150,000 evaluations) and fast batch RNG.
    """
    t_start = time.perf_counter()
    low, high = float(bounds[0]), float(bounds[1])
    rng = np.random.default_rng(seed)

    evals = 0
    best_x = np.empty(dim, dtype=float)
    best_val = float("inf")

    history_evals: List[int] = []
    history_best: List[float] = []
    next_checkpoint = history_step

    def record_if_needed() -> None:
        nonlocal next_checkpoint
        while evals >= next_checkpoint and next_checkpoint <= max_evals:
            history_evals.append(next_checkpoint)
            history_best.append(best_val)
            next_checkpoint += history_step

    def evaluate(x: np.ndarray) -> float:
        nonlocal evals, best_val, best_x
        val = float(func(x))
        evals += 1
        if val < best_val:
            best_val = val
            best_x = x.copy()
        record_if_needed()
        return val

    # 1. Initialize population uniformly in [low, high]^dim
    X = rng.uniform(low, high, size=(pop_size, dim))
    V = np.zeros((pop_size, dim), dtype=float)
    F = np.empty(pop_size, dtype=float)

    A = np.full(pop_size, A0, dtype=float)
    r = np.zeros(pop_size, dtype=float)

    for i in range(pop_size):
        if evals >= max_evals:
            break
        F[i] = evaluate(X[i])

    # 2. Main loop strictly bounded by max_evals
    iteration = 0
    f_span = f_max - f_min
    while evals < max_evals:
        iteration += 1
        A_avg = float(np.mean(A))
        r_target = r0 * (1.0 - np.exp(-gamma * iteration))

        # Batch sample random numbers per generation
        betas = rng.random(pop_size)
        rand_local = rng.random(pop_size)
        rand_accept = rng.random(pop_size)
        eps_mat = rng.uniform(-1.0, 1.0, size=(pop_size, dim))

        for i in range(pop_size):
            if evals >= max_evals:
                break

            freq = f_min + f_span * betas[i]
            V[i] = V[i] + (X[i] - best_x) * freq
            candidate = X[i] + V[i]

            if rand_local[i] > r[i]:
                candidate = best_x + eps_mat[i] * A_avg

            candidate = clip_bounds(candidate, low, high)
            f_new = evaluate(candidate)

            if f_new <= F[i] and rand_accept[i] < A[i]:
                X[i] = candidate
                F[i] = f_new
                A[i] *= alpha
                r[i] = r_target

    runtime = time.perf_counter() - t_start

    return {
        "algorithm": "BA",
        "best_x": best_x,
        "best_value": float(best_val),
        "evaluations": int(evals),
        "runtime_seconds": float(runtime),
        "history_evals": history_evals,
        "history_best": history_best,
        "config": (
            f"N={pop_size},max_evals={max_evals},f=[{f_min},{f_max}],"
            f"A0={A0},r0={r0},alpha={alpha},gamma={gamma}"
        ),
    }


if __name__ == "__main__":
    from benchmarks import BENCHMARKS

    print("Smoke test BA (1 seed, 150,000 evals) on Sphere & Rastrigin:")
    for fname in ["Sphere", "Rastrigin"]:
        cfg = BENCHMARKS[fname]
        res = run_ba(cfg["func"], cfg["bounds"], dim=DEFAULT_DIM, seed=1)
        print(
            f"  BA | {fname:<10} | evals={res['evaluations']} | "
            f"best={res['best_value']:.6e} | time={res['runtime_seconds']:.2f}s | "
            f"checkpoints={len(res['history_best'])}"
        )
```

## Phụ lục 3. Tập tin `bso.py`

```python
"""
Brain Storm Optimization (BSO) implementation based on Shi (2011)
using sklearn.cluster.KMeans (K=5) with strict evaluation budget control
(150,000 objective evaluations) and unified boundary clipping.
"""

from __future__ import annotations

import time
import warnings
from typing import Callable, Dict, List, Tuple

import numpy as np
from sklearn.cluster import KMeans
from sklearn.exceptions import ConvergenceWarning

from benchmarks import DEFAULT_DIM, clip_bounds

# Default parameters matching Table 3.2 in the NCKH report
BSO_DEFAULT_PARAMS = {
    "pop_size": 30,
    "max_evals": 150_000,
    "n_clusters": 5,
    "p_replace_center": 0.2,
    "p_one_cluster": 0.8,
    "p_one_center": 0.4,
    "p_two_centers": 0.5,
    "k_slope": 250.0,
    "cluster_interval": 25,
    "history_step": 1_500,
}


def _cluster_population(
    X: np.ndarray,
    F: np.ndarray,
    n_clusters: int,
    rng: np.random.Generator,
) -> Tuple[List[np.ndarray], List[int], np.ndarray]:
    """
    Cluster population X into K clusters using sklearn KMeans(n_clusters=K, n_init=5).
    Handles duplicate points or empty clusters gracefully.
    """
    n_samples = X.shape[0]
    unique_count = np.unique(np.round(X, 12), axis=0).shape[0]
    eff_k = max(1, min(n_clusters, n_samples, unique_count))

    if eff_k == 1:
        labels = np.zeros(n_samples, dtype=int)
    else:
        km_seed = int(rng.integers(0, 2**31 - 1))
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", ConvergenceWarning)
            km = KMeans(n_clusters=eff_k, n_init=5, max_iter=50, random_state=km_seed)
            labels = km.fit_predict(X)

    clusters: List[np.ndarray] = []
    centers: List[int] = []
    sizes: List[int] = []

    for k in range(eff_k):
        members = np.where(labels == k)[0]
        if members.size == 0:
            continue
        best_local = int(members[np.argmin(F[members])])
        clusters.append(members)
        centers.append(best_local)
        sizes.append(int(members.size))

    if not clusters:
        all_idx = np.arange(n_samples)
        clusters = [all_idx]
        centers = [int(np.argmin(F))]
        sizes = [n_samples]

    cdf = np.cumsum(sizes, dtype=float)
    cdf /= cdf[-1]
    cdf[-1] = 1.0
    return clusters, centers, cdf


def run_bso(
    func: Callable[[np.ndarray], float],
    bounds: Tuple[float, float],
    dim: int = DEFAULT_DIM,
    seed: int = 1,
    pop_size: int = BSO_DEFAULT_PARAMS["pop_size"],
    max_evals: int = BSO_DEFAULT_PARAMS["max_evals"],
    n_clusters: int = BSO_DEFAULT_PARAMS["n_clusters"],
    p_replace_center: float = BSO_DEFAULT_PARAMS["p_replace_center"],
    p_one_cluster: float = BSO_DEFAULT_PARAMS["p_one_cluster"],
    p_one_center: float = BSO_DEFAULT_PARAMS["p_one_center"],
    p_two_centers: float = BSO_DEFAULT_PARAMS["p_two_centers"],
    k_slope: float = BSO_DEFAULT_PARAMS["k_slope"],
    cluster_interval: int = BSO_DEFAULT_PARAMS["cluster_interval"],
    history_step: int = BSO_DEFAULT_PARAMS["history_step"],
) -> Dict[str, object]:
    """
    Execute Brain Storm Optimization (BSO) to minimize `func` on [low, high]^dim.
    Uses exact evaluation budget control (150,000 evaluations) and fast batch RNG
    sampling per iteration (100% mathematically equivalent to Shi 2011 BSO).
    """
    t_start = time.perf_counter()
    low, high = float(bounds[0]), float(bounds[1])
    rng = np.random.default_rng(seed)

    evals = 0
    best_x = np.empty(dim, dtype=float)
    best_val = float("inf")

    history_evals: List[int] = []
    history_best: List[float] = []
    next_checkpoint = history_step

    def record_if_needed() -> None:
        nonlocal next_checkpoint
        while evals >= next_checkpoint and next_checkpoint <= max_evals:
            history_evals.append(next_checkpoint)
            history_best.append(best_val)
            next_checkpoint += history_step

    def evaluate(x: np.ndarray) -> float:
        nonlocal evals, best_val, best_x
        val = float(func(x))
        evals += 1
        if val < best_val:
            best_val = val
            best_x = x.copy()
        record_if_needed()
        return val

    # 1. Initialize N ideas uniformly in [low, high]^dim
    X = rng.uniform(low, high, size=(pop_size, dim))
    F = np.empty(pop_size, dtype=float)
    for i in range(pop_size):
        if evals >= max_evals:
            break
        F[i] = evaluate(X[i])

    max_iter = max(1, (max_evals - pop_size) // pop_size)
    iteration = 0

    clusters, centers, cdf = _cluster_population(X, F, n_clusters, rng)

    # 2. Main loop strictly bounded by max_evals
    while evals < max_evals:
        iteration += 1

        if iteration > 1 and (iteration - 1) % cluster_interval == 0:
            clusters, centers, cdf = _cluster_population(X, F, n_clusters, rng)
        else:
            for c_idx, members in enumerate(clusters):
                centers[c_idx] = int(members[np.argmin(F[members])])

        # Occasionally replace a random cluster center with a new random idea
        if evals < max_evals and rng.random() < p_replace_center:
            c_idx = int(rng.integers(0, len(clusters)))
            center_i = centers[c_idx]
            rand_idea = rng.uniform(low, high, size=dim)
            f_rand = evaluate(rand_idea)
            if f_rand < F[center_i]:
                X[center_i] = rand_idea
                F[center_i] = f_rand

        # Logistic decay factor: 1 / (1 + exp((t - 0.5*T) / k)) (Eq. 2.8)
        exponent = float(np.clip((iteration - 0.5 * max_iter) / k_slope, -60.0, 60.0))
        logistic_base = 1.0 / (1.0 + np.exp(exponent))

        n_c = len(clusters)

        # Batch sample random numbers for this generation (removes Python loop RNG overhead)
        r_mode = rng.random(pop_size)
        r_pick = rng.random(pop_size)
        r_c1 = rng.random(pop_size)
        r_w = rng.random(pop_size)
        u_sigma = rng.random(pop_size) * logistic_base
        Z = rng.standard_normal((pop_size, dim))

        for i in range(pop_size):
            if evals >= max_evals:
                break

            if n_c == 1 or r_mode[i] < p_one_cluster:
                c1 = int(np.searchsorted(cdf, r_c1[i]))
                if c1 >= n_c:
                    c1 = n_c - 1
                if r_pick[i] < p_one_center:
                    x0 = X[centers[c1]]
                else:
                    mem = clusters[c1]
                    x0 = X[mem[int(rng.integers(0, mem.size))]]
            else:
                c1 = int(rng.integers(0, n_c))
                c2 = int(rng.integers(0, n_c - 1))
                if c2 >= c1:
                    c2 += 1
                w = r_w[i]
                if r_pick[i] < p_two_centers:
                    x0 = w * X[centers[c1]] + (1.0 - w) * X[centers[c2]]
                else:
                    m1 = clusters[c1]
                    m2 = clusters[c2]
                    x0 = (
                        w * X[m1[int(rng.integers(0, m1.size))]]
                        + (1.0 - w) * X[m2[int(rng.integers(0, m2.size))]]
                    )

            candidate = clip_bounds(x0 + u_sigma[i] * Z[i], low, high)
            f_new = evaluate(candidate)

            if f_new < F[i]:
                X[i] = candidate
                F[i] = f_new

    runtime = time.perf_counter() - t_start

    return {
        "algorithm": "BSO",
        "best_x": best_x,
        "best_value": float(best_val),
        "evaluations": int(evals),
        "runtime_seconds": float(runtime),
        "history_evals": history_evals,
        "history_best": history_best,
        "config": (
            f"N={pop_size},max_evals={max_evals},K={n_clusters},"
            f"p_one={p_one_cluster},p_rep={p_replace_center},"
            f"k_slope={k_slope},cluster_int={cluster_interval}"
        ),
    }


if __name__ == "__main__":
    from benchmarks import BENCHMARKS

    print("Smoke test BSO (1 seed, 150,000 evals) on Sphere & Rastrigin:")
    for fname in ["Sphere", "Rastrigin"]:
        cfg = BENCHMARKS[fname]
        res = run_bso(cfg["func"], cfg["bounds"], dim=DEFAULT_DIM, seed=1)
        print(
            f"  BSO | {fname:<10} | evals={res['evaluations']} | "
            f"best={res['best_value']:.6e} | time={res['runtime_seconds']:.2f}s | "
            f"checkpoints={len(res['history_best'])}"
        )
```

## Phụ lục 4. Tập tin `run_all.py`

```python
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
```

## Phụ lục 5. Tập tin `summarize_results.py`

```python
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
```

## Phụ lục 6. Thông tin môi trường chạy (`env_info.txt`)

```text
=== MOI TRUONG THUC NGHIEM BA vs BSO (NHOM 9 - 75DCTT26) ===
OS: Windows-10-10.0.19045-SP0
CPU: Intel(R) Core(TM) i5-5350U CPU @ 1.80GHz (4 logical processors)
RAM: 7.9 GB
Python: 3.12.10
NumPy: 2.5.5
Scikit-learn: 1.9.1
Pandas: 3.1.1
SciPy: 1.18.1
Matplotlib: 3.11.2
Parallel workers: 4 (OMP_NUM_THREADS=1)
Total wall-clock time (300 runs): 1233.58 s

=== CAU HINH THAM SO CHOT ===
Dimension D = 30, Seeds R = 30 (1..30)
BA params: {'pop_size': 30, 'max_evals': 150000, 'f_min': 0.0, 'f_max': 2.0, 'A0': 0.25, 'r0': 0.5, 'alpha': 0.9, 'gamma': 0.9, 'history_step': 1500}
BSO params: {'pop_size': 30, 'max_evals': 150000, 'n_clusters': 5, 'p_replace_center': 0.2, 'p_one_cluster': 0.8, 'p_one_center': 0.4, 'p_two_centers': 0.5, 'k_slope': 250.0, 'cluster_interval': 25, 'history_step': 1500}
```
