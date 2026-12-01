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
