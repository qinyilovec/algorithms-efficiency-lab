"""运行两个问题的算法效率实验：计时、正确性校验、复杂度拟合、绘图、导出 CSV/JSON。"""
from __future__ import annotations

import os
import sys
import json
import time
import csv
import platform

import numpy as np
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
RES = os.path.join(ROOT, "results")
FIG = os.path.join(ROOT, "figures")
os.makedirs(RES, exist_ok=True)
os.makedirs(FIG, exist_ok=True)
sys.path.insert(0, HERE)

from sorting_algorithms import (  # noqa: E402
    insertion_sort,
    merge_sort,
    quick_sort,
    heap_sort,
    quick_sort_first_pivot,
)
import maxsubarray_algorithms as msa  # noqa: E402

plt.rcParams.update({
    "figure.dpi": 130,
    "savefig.dpi": 160,
    "font.size": 11,
    "axes.grid": True,
    "grid.alpha": 0.30,
    "axes.axisbelow": True,
    "legend.frameon": False,
})

COLORS = {
    "insertion": "#d62728", "merge": "#1f77b4", "quick": "#2ca02c", "heap": "#ff7f0e",
    "cubic": "#d62728", "quadratic": "#ff7f0e", "divide_conquer": "#1f77b4", "kadane": "#2ca02c",
}
LABELS = {
    "insertion": "Insertion sort", "merge": "Merge sort", "quick": "Quick sort (random pivot)",
    "heap": "Heap sort", "cubic": "Brute force O(n^3)", "quadratic": "Brute force O(n^2)",
    "divide_conquer": "Divide & conquer O(n log n)", "kadane": "Kadane O(n)",
}

BUDGET = 2.5  # 单个 (算法, n) 的最优耗时超过该值即不再增大 n


def measure(fn, arg, reps):
    """重复测量取最小值，降低操作系统噪声影响。"""
    best = float("inf")
    for _ in range(reps):
        t0 = time.perf_counter()
        fn(arg)
        dt = time.perf_counter() - t0
        if dt < best:
            best = dt
    return best


def reps_for(n):
    if n <= 1000:
        return 10
    if n <= 5000:
        return 5
    if n <= 20000:
        return 3
    return 2


def sort_input(n, kind="random"):
    rng = np.random.default_rng(10000 + n)
    if kind == "random":
        return rng.integers(0, 1_000_000, size=n).tolist()
    if kind == "sorted":
        return list(range(n))
    if kind == "reversed":
        return list(range(n, 0, -1))
    raise ValueError(kind)


def maxsub_input(n):
    rng = np.random.default_rng(20000 + n)
    return rng.integers(-1000, 1001, size=n).tolist()


def write_rows(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


def fit_exponent(ns, ts):
    """对 log t = k log n + b 做最小二乘，返回幂指数 k 与 R^2。"""
    if len(ns) < 3:
        return None, None
    x = np.log(np.asarray(ns, dtype=float))
    y = np.log(np.asarray(ts, dtype=float))
    slope, intercept = np.polyfit(x, y, 1)
    yhat = slope * x + intercept
    ss_res = float(np.sum((y - yhat) ** 2))
    ss_tot = float(np.sum((y - y.mean()) ** 2))
    r2 = 1.0 - ss_res / ss_tot if ss_tot > 0 else 1.0
    return float(slope), float(r2)


SORT_ALGOS = [
    ("insertion", insertion_sort),
    ("merge", merge_sort),
    ("quick", lambda a: quick_sort(a, seed=12345, randomize=True)),
    ("heap", heap_sort),
]
SORT_SIZES = [500, 1000, 2000, 5000, 10000, 20000, 50000, 100000]

MAXSUB_ALGOS = [
    ("cubic", msa.max_subarray_cubic),
    ("quadratic", msa.max_subarray_quadratic),
    ("divide_conquer", msa.max_subarray_divide_conquer),
    ("kadane", msa.max_subarray_kadane),
]
MAXSUB_SIZES = [50, 100, 200, 400, 800, 1600, 3200, 6400, 12800, 25600, 51200]


def validate():
    ok = True
    import random as _r
    rng = _r.Random(1)
    for n in [0, 1, 2, 5, 20, 50]:
        a = [rng.randint(-50, 50) for _ in range(n)]
        ref = sorted(a)
        for name, f in [("insertion", insertion_sort), ("merge", merge_sort),
                        ("quick", lambda x: quick_sort(x)), ("heap", heap_sort)]:
            if f(a) != ref:
                ok = False
                print(f"[VALIDATION] sort mismatch n={n} algo={name}")
        if n >= 1:
            vals = {name: fn(a) for name, fn in MAXSUB_ALGOS}
            if len(set(vals.values())) != 1:
                ok = False
                print(f"[VALIDATION] maxsub mismatch n={n} {vals}")
    for a in ([-3, -1, -7, -2], [5], [1, 2, 3, 4], [-1, -2, 5, -1, 3]):
        vals = {name: fn(a) for name, fn in MAXSUB_ALGOS}
        if len(set(vals.values())) != 1:
            ok = False
            print(f"[VALIDATION] maxsub edge mismatch {a} {vals}")
    print("[VALIDATION]", "OK" if ok else "FAILED", flush=True)
    return ok


def run_sorting():
    data = {}
    for name, fn in SORT_ALGOS:
        ns, ts, rp = [], [], []
        for n in SORT_SIZES:
            arr = sort_input(n, "random")
            reps = reps_for(n)
            dt = measure(fn, arr, reps)
            ns.append(n); ts.append(dt); rp.append(reps)
            print(f"[sort/{name:<9}] n={n:>7} t={dt:9.6f}s reps={reps}", flush=True)
            if dt > BUDGET:
                break
        data[name] = {"n": ns, "t": ts, "reps": rp}
    rows = []
    for name in data:
        for n, t, r in zip(data[name]["n"], data[name]["t"], data[name]["reps"]):
            rows.append([name, n, f"{t:.8f}", r])
    write_rows(os.path.join(RES, "sorting_times.csv"), ["algorithm", "n", "time_s", "reps"], rows)
    return data


def run_insertion_cases():
    sizes = [1000, 2000, 4000, 8000]
    cases = ["sorted", "random", "reversed"]
    data = {}
    for case in cases:
        ns, ts = [], []
        for n in sizes:
            arr = sort_input(n, case)
            dt = measure(insertion_sort, arr, 3)
            ns.append(n); ts.append(dt)
            print(f"[ins/{case:<8}] n={n:>6} t={dt:9.6f}s", flush=True)
            if dt > BUDGET:
                break
        data[case] = {"n": ns, "t": ts}
    rows = []
    for case in cases:
        for n, t in zip(data[case]["n"], data[case]["t"]):
            rows.append([case, n, f"{t:.8f}"])
    write_rows(os.path.join(RES, "sorting_insertion_cases.csv"), ["case", "n", "time_s"], rows)
    return data


def run_quicksort_worstcase():
    sizes = [1000, 2000, 4000, 8000, 16000]
    configs = [
        ("first_pivot_sorted", quick_sort_first_pivot),
        ("random_pivot_sorted", lambda a: quick_sort(a, seed=7, randomize=True)),
    ]
    data = {}
    for label, fn in configs:
        ns, ts = [], []
        for n in sizes:
            arr = sort_input(n, "sorted")
            reps = 4 if n <= 4000 else 2
            dt = measure(fn, arr, reps)
            ns.append(n); ts.append(dt)
            print(f"[qsw/{label:<20}] n={n:>6} t={dt:9.6f}s", flush=True)
            if dt > BUDGET:
                break
        data[label] = {"n": ns, "t": ts}
    rows = []
    for label in data:
        for n, t in zip(data[label]["n"], data[label]["t"]):
            rows.append([label, n, f"{t:.8f}"])
    write_rows(os.path.join(RES, "quicksort_worstcase.csv"), ["case", "n", "time_s"], rows)
    return data


def run_maxsub():
    data = {}
    for name, fn in MAXSUB_ALGOS:
        ns, ts, rp = [], [], []
        for n in MAXSUB_SIZES:
            arr = maxsub_input(n)
            reps = reps_for(n)
            dt = measure(fn, arr, reps)
            ns.append(n); ts.append(dt); rp.append(reps)
            print(f"[maxsub/{name:<14}] n={n:>6} t={dt:9.6f}s reps={reps}", flush=True)
            if dt > BUDGET:
                break
        data[name] = {"n": ns, "t": ts, "reps": rp}
    rows = []
    for name in data:
        for n, t, r in zip(data[name]["n"], data[name]["t"], data[name]["reps"]):
            rows.append([name, n, f"{t:.8f}", r])
    write_rows(os.path.join(RES, "maxsub_times.csv"), ["algorithm", "n", "time_s", "reps"], rows)
    return data


def plot_sorting(data):
    fig, ax = plt.subplots(figsize=(7.2, 4.6))
    for name in ["insertion", "merge", "quick", "heap"]:
        d = data[name]
        ax.plot(d["n"], d["t"], "o-", color=COLORS[name], label=LABELS[name], ms=5)
    ax.set_xscale("log"); ax.set_yscale("log")
    ax.set_xlabel("Input size n"); ax.set_ylabel("Runtime (s)")
    ax.set_title("Sorting: runtime vs input size (log-log)")
    ax.legend()
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "sorting_loglog.png")); plt.close(fig)

    fig, ax = plt.subplots(figsize=(7.0, 4.3))
    for name in ["insertion", "merge", "quick", "heap"]:
        d = data[name]
        ax.plot(d["n"], d["t"], "o-", color=COLORS[name], label=LABELS[name], ms=5)
    ax.set_xlabel("Input size n"); ax.set_ylabel("Runtime (s)")
    ax.set_title("Sorting: runtime vs input size (linear axes)")
    ax.legend()
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "sorting_linear.png")); plt.close(fig)


def plot_insertion_cases(data):
    fig, ax = plt.subplots(figsize=(6.6, 4.2))
    styles = {
        "sorted": ("Best case: already sorted, O(n)", "#2ca02c"),
        "random": ("Average case: random, O(n^2)", "#1f77b4"),
        "reversed": ("Worst case: reverse sorted, O(n^2)", "#d62728"),
    }
    for case in ["sorted", "random", "reversed"]:
        d = data[case]; lab, c = styles[case]
        ax.plot(d["n"], d["t"], "o-", color=c, label=lab, ms=5)
    ax.set_xlabel("n"); ax.set_ylabel("Runtime (s)")
    ax.set_title("Insertion sort: best / average / worst cases")
    ax.legend(fontsize=8.5)
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "insertion_cases.png")); plt.close(fig)


def plot_quicksort_worst(data):
    fig, ax = plt.subplots(figsize=(6.6, 4.2))
    lab = {
        "first_pivot_sorted": ("First-element pivot on sorted input, O(n^2)", "#d62728"),
        "random_pivot_sorted": ("Random pivot on sorted input, O(n log n)", "#1f77b4"),
    }
    for k in ["first_pivot_sorted", "random_pivot_sorted"]:
        d = data[k]; l, c = lab[k]
        ax.plot(d["n"], d["t"], "o-", color=c, label=l, ms=5)
    ax.set_xlabel("n (input already sorted)"); ax.set_ylabel("Runtime (s)")
    ax.set_title("Quicksort worst case: pivot strategy matters")
    ax.legend(fontsize=8.0)
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "quicksort_worstcase.png")); plt.close(fig)


def plot_maxsub(data):
    fig, ax = plt.subplots(figsize=(7.2, 4.6))
    for name in ["cubic", "quadratic", "divide_conquer", "kadane"]:
        d = data[name]
        ax.plot(d["n"], d["t"], "o-", color=COLORS[name], label=LABELS[name], ms=5)
    ax.set_xscale("log"); ax.set_yscale("log")
    ax.set_xlabel("Array length n"); ax.set_ylabel("Runtime (s)")
    ax.set_title("Maximum subarray: runtime vs input size (log-log)")
    ax.legend(fontsize=8.5)
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "maxsub_loglog.png")); plt.close(fig)

    fig, ax = plt.subplots(figsize=(7.0, 4.3))
    for name in ["cubic", "quadratic", "divide_conquer", "kadane"]:
        d = data[name]
        ax.plot(d["n"], d["t"], "o-", color=COLORS[name], label=LABELS[name], ms=5)
    ax.set_xlabel("Array length n"); ax.set_ylabel("Runtime (s)")
    ax.set_title("Maximum subarray: runtime vs input size (linear axes)")
    ax.legend(fontsize=8.5)
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "maxsub_linear.png")); plt.close(fig)


def summarize_block(data, order):
    out = {}
    for name in order:
        d = data[name]
        exp, r2 = fit_exponent(d["n"], d["t"])
        out[name] = {
            "n": d["n"], "t": d["t"], "fit_exp": exp, "fit_r2": r2,
            "max_n": d["n"][-1], "time_at_max": d["t"][-1],
        }
    common = set(data[order[0]]["n"])
    for name in order[1:]:
        common &= set(data[name]["n"])
    common_n = max(common) if common else None
    at_n = {}
    if common_n is not None:
        for name in order:
            i = data[name]["n"].index(common_n)
            at_n[name] = data[name]["t"][i]
    return out, common_n, at_n


def main():
    t_start = time.time()
    ok = validate()
    sort_data = run_sorting()
    ins_data = run_insertion_cases()
    qs_data = run_quicksort_worstcase()
    max_data = run_maxsub()

    env = {
        "python": sys.version.split()[0],
        "numpy": np.__version__,
        "platform": platform.platform(),
        "processor": platform.processor(),
        "machine": platform.machine(),
        "cpu_count": os.cpu_count(),
    }

    s_out, s_cn, s_at = summarize_block(sort_data, ["insertion", "merge", "quick", "heap"])
    m_out, m_cn, m_at = summarize_block(max_data, ["cubic", "quadratic", "divide_conquer", "kadane"])

    summary = {
        "env": env,
        "validation_ok": ok,
        "budget_s": BUDGET,
        "sorting": {"algorithms": s_out, "common_n": s_cn, "time_at_common_n": s_at,
                    "insertion_cases": ins_data, "quicksort_worstcase": qs_data},
        "maxsub": {"algorithms": m_out, "common_n": m_cn, "time_at_common_n": m_at},
    }
    with open(os.path.join(RES, "summary.json"), "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)

    plot_sorting(sort_data)
    plot_insertion_cases(ins_data)
    plot_quicksort_worst(qs_data)
    plot_maxsub(max_data)

    print(f"\n[DONE] total {time.time() - t_start:.1f}s ; validation_ok={ok}", flush=True)


if __name__ == "__main__":
    main()
