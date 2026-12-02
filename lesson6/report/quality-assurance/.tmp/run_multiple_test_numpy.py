"""Reproduce the course calculations without external statistical packages."""
from __future__ import annotations

import csv
import json
import math
from pathlib import Path

import numpy as np


ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "leukemia.csv"
ALPHA = 0.05


def betacf(a: float, b: float, x: float) -> float:
    # Continued fraction for the regularized incomplete beta function.
    qab, qap, qam = a + b, a + 1.0, a - 1.0
    c, d = 1.0, 1.0 - qab * x / qap
    tiny = 1e-300
    if abs(d) < tiny:
        d = tiny
    d = 1.0 / d
    h = d
    for m in range(1, 201):
        m2 = 2 * m
        aa = m * (b - m) * x / ((qam + m2) * (a + m2))
        d = 1.0 + aa * d
        if abs(d) < tiny:
            d = tiny
        c = 1.0 + aa / c
        if abs(c) < tiny:
            c = tiny
        d = 1.0 / d
        h *= d * c
        aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))
        d = 1.0 + aa * d
        if abs(d) < tiny:
            d = tiny
        c = 1.0 + aa / c
        if abs(c) < tiny:
            c = tiny
        d = 1.0 / d
        delta = d * c
        h *= delta
        if abs(delta - 1.0) < 3e-14:
            break
    return h


def ibeta(a: float, b: float, x: float) -> float:
    if x <= 0.0:
        return 0.0
    if x >= 1.0:
        return 1.0
    log_bt = (math.lgamma(a + b) - math.lgamma(a) - math.lgamma(b)
              + a * math.log(x) + b * math.log1p(-x))
    bt = math.exp(log_bt)
    if x < (a + 1.0) / (a + b + 2.0):
        return bt * betacf(a, b, x) / a
    return 1.0 - bt * betacf(b, a, 1.0 - x) / b


def t_two_sided_pvalue(t: np.ndarray, df: np.ndarray | float) -> np.ndarray:
    t_arr = np.asarray(t, dtype=float)
    df_arr = np.broadcast_to(np.asarray(df, dtype=float), t_arr.shape)
    flat = [ibeta(float(d / 2.0), 0.5, float(d / (d + v * v)))
            for v, d in zip(np.abs(t_arr).ravel(), df_arr.ravel())]
    return np.asarray(flat).reshape(t_arr.shape)


def t_quantile(prob: float, df: float) -> float:
    lo, hi = 0.0, 1.0
    while 1.0 - 0.5 * float(t_two_sided_pvalue(np.array([hi]), df)[0]) < prob:
        hi *= 2.0
    for _ in range(80):
        mid = (lo + hi) / 2.0
        cdf = 1.0 - 0.5 * float(t_two_sided_pvalue(np.array([mid]), df)[0])
        if cdf < prob:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2.0


def adjust(p: np.ndarray) -> tuple[np.ndarray, np.ndarray]:
    p = np.asarray(p, dtype=float)
    m = len(p)
    order = np.argsort(p, kind="stable")
    ranks = np.arange(1, m + 1)
    sorted_adjusted = np.minimum.accumulate((p[order] * m / ranks)[::-1])[::-1]
    bh = np.empty(m)
    bh[order] = np.minimum(sorted_adjusted, 1.0)
    return np.minimum(m * p, 1.0), bh


def equal_var_p(a: np.ndarray, b: np.ndarray) -> np.ndarray:
    na, nb = a.shape[0], b.shape[0]
    va = a.var(axis=0, ddof=1)
    vb = b.var(axis=0, ddof=1)
    sp2 = ((na - 1) * va + (nb - 1) * vb) / (na + nb - 2)
    t = (a.mean(axis=0) - b.mean(axis=0)) / np.sqrt(sp2 * (1.0 / na + 1.0 / nb))
    return t_two_sided_pvalue(t, float(na + nb - 2))


def simulate(repeats: int, seed: int, delta: float, signals: int) -> list[dict]:
    rng = np.random.default_rng(seed)
    truth = np.arange(1000) < signals
    rows = []
    for run in range(repeats):
        a = rng.normal(size=(11, 1000))
        b = rng.normal(size=(27, 1000))
        a[:, truth] += delta
        p = equal_var_p(a, b)
        bonf, bh = adjust(p)
        for method, values in (("raw", p), ("bonferroni", bonf), ("bh", bh)):
            rejected = values <= ALPHA
            r = int(rejected.sum())
            v = int((rejected & ~truth).sum())
            s = int((rejected & truth).sum())
            rows.append({"run": run, "method": method, "R": r, "V": v, "S": s,
                         "FDP": v / max(r, 1), "any_false": int(v > 0),
                         "power": None if signals == 0 else s / signals})
    return rows


def summarize(rows: list[dict], include_variation: bool = False) -> dict:
    result = {}
    for method in ("raw", "bonferroni", "bh"):
        part = [r for r in rows if r["method"] == method]
        rvals = np.array([r["R"] for r in part], dtype=float)
        out = {
            "mean_R": float(rvals.mean()), "mean_V": float(np.mean([r["V"] for r in part])),
            "FWER_estimate": float(np.mean([r["any_false"] for r in part])),
            "FDR_estimate": float(np.mean([r["FDP"] for r in part])),
        }
        if part[0]["power"] is not None:
            out["mean_power"] = float(np.mean([r["power"] for r in part]))
        if include_variation:
            out.update({"sd_R": float(rvals.std(ddof=1)),
                        "p05_R": float(np.quantile(rvals, .05)),
                        "p95_R": float(np.quantile(rvals, .95)),
                        "first_R": int(part[0]["R"])})
        result[method] = out
    return result


def read_data() -> tuple[list[str], np.ndarray, np.ndarray, np.ndarray]:
    with DATA.open(newline="", encoding="utf-8") as f:
        reader = csv.reader(f)
        header = next(reader)
        rows = list(reader)
    split = np.array([r[1] for r in rows])
    diagnosis = np.array([r[2] for r in rows])
    values = np.asarray([[float(v) for v in r[3:]] for r in rows], dtype=float)
    return header[3:], split, diagnosis, values


def welch(probes: list[str], x: np.ndarray, diagnosis: np.ndarray) -> dict:
    a = x[diagnosis == "AML"]
    b = x[diagnosis == "ALL"]
    na, nb = len(a), len(b)
    ma, mb = a.mean(axis=0), b.mean(axis=0)
    va, vb = a.var(axis=0, ddof=1), b.var(axis=0, ddof=1)
    se2 = va / na + vb / nb
    se = np.sqrt(se2)
    delta = ma - mb
    t = delta / se
    df = se2 * se2 / ((va / na) ** 2 / (na - 1) + (vb / nb) ** 2 / (nb - 1))
    p = t_two_sided_pvalue(t, df)
    bonf, bh = adjust(p)
    crit = np.array([t_quantile(.975, float(d)) for d in df])
    pooled = np.sqrt(((na - 1) * va + (nb - 1) * vb) / (na + nb - 2))
    return {"probe": np.asarray(probes), "n_AML": na, "n_ALL": nb, "mean_AML": ma,
            "mean_ALL": mb, "delta": delta, "ci_low": delta - crit * se,
            "ci_high": delta + crit * se, "cohen_d": delta / pooled,
            "raw": p, "bonferroni": bonf, "bh": bh}


def main() -> None:
    null_rows = simulate(1000, 42, 0.0, 0)
    strong_rows = simulate(1000, 42, 1.0, 100)
    weak_rows = simulate(1000, 42, 0.5, 100)
    probes, split, diagnosis, values = read_data()
    discovery = welch(probes, values[split == "train"], diagnosis[split == "train"])
    order = np.lexsort((discovery["probe"], discovery["raw"]))
    counts = {key: int((discovery[key] <= ALPHA).sum()) for key in ("raw", "bonferroni", "bh")}
    candidates = order[discovery["bh"][order] <= ALPHA][:10]
    cand_probes = discovery["probe"][candidates].tolist()
    test_indices = [probes.index(p) for p in cand_probes]
    replication = welch(cand_probes, values[split == "test"][:, test_indices], diagnosis[split == "test"])
    same = np.sign(replication["delta"]) == np.sign(discovery["delta"][candidates])
    replicated = (replication["bonferroni"] <= ALPHA) & same
    discovery_rows = []
    replication_rows = []
    for j, idx in enumerate(candidates):
        discovery_rows.append({
            "probe": str(discovery["probe"][idx]), "n_AML": int(discovery["n_AML"]), "n_ALL": int(discovery["n_ALL"]),
            "delta_AML_minus_ALL": float(discovery["delta"][idx]), "ci95_low": float(discovery["ci_low"][idx]),
            "ci95_high": float(discovery["ci_high"][idx]), "cohen_d": float(discovery["cohen_d"][idx]),
            "raw": float(discovery["raw"][idx]), "bonferroni": float(discovery["bonferroni"][idx]), "bh": float(discovery["bh"][idx]),
        })
        replication_rows.append({
            "probe": str(cand_probes[j]), "n_AML": int(replication["n_AML"]), "n_ALL": int(replication["n_ALL"]),
            "discovery_delta": float(discovery["delta"][idx]), "delta_AML_minus_ALL": float(replication["delta"][j]),
            "ci95_low": float(replication["ci_low"][j]), "ci95_high": float(replication["ci_high"][j]),
            "raw": float(replication["raw"][j]), "bonferroni": float(replication["bonferroni"][j]),
            "same_direction": bool(same[j]), "replicated": bool(replicated[j]),
        })
    output = {
        "simulation_all_null": summarize(null_rows, include_variation=True),
        "simulation_signal_1_0": summarize(strong_rows),
        "simulation_signal_0_5": summarize(weak_rows),
        "discovery": {"family_size": len(probes), "bonferroni_raw_threshold": ALPHA / len(probes), "counts": counts,
                      "candidates": discovery_rows},
        "replication": {"candidate_count": len(candidates), "replicated_count": int(replicated.sum()), "rows": replication_rows},
    }
    out = ROOT / ".tmp" / "multiple-test" / "student-results" / "course-analysis.json"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(output, ensure_ascii=False, indent=2), encoding="utf-8")
    print(out)


if __name__ == "__main__":
    main()
