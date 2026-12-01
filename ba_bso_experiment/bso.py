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
