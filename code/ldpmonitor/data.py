"""Populations: synthetic generators with several error mechanisms, and loaders for two real dirty datasets.

Every population is a (kx, ky) table of user counts plus the Domain (reference table) the collector knows.
Synthetic errors are generated at count level and recorded in `info` so experiments know the ground truth.
"""
import csv
import json
import os
import re

import numpy as np

from .constraints import OTHER, Domain

HERE = os.path.dirname(os.path.abspath(__file__))
RAW = os.path.normpath(os.path.join(HERE, "..", "..", "data", "raw"))


# =================================================================================================================
# Synthetic
# =================================================================================================================
def synthetic_domain(kx=50, ky=10, multi_share=0.1, second_share=0.2, zipf=1.1, seed=0):
    """x values with Zipf weights; each x has one primary allowed y, and some x have a second allowed y."""
    rng = np.random.default_rng(seed)
    primary = np.concatenate([np.arange(ky), rng.integers(0, ky, kx - ky)])
    rng.shuffle(primary)
    allowed = np.zeros((kx, ky + 1), bool)
    allowed[np.arange(kx), primary] = True
    second = np.full(kx, -1)
    for x in rng.choice(kx, size=int(round(multi_share * kx)), replace=False):
        second[x] = (primary[x] + rng.integers(1, ky)) % ky
        allowed[x, second[x]] = True
    w = 1.0 / np.arange(1, kx + 1) ** zipf
    meta = {"weights": w / w.sum(), "primary": primary, "second": second, "second_share": second_share}
    return Domain([f"x{i}" for i in range(kx)], [f"y{j}" for j in range(ky)] + [OTHER], allowed, meta)


def clean_table(n, domain, rng):
    m = domain.meta
    per_x = rng.multinomial(n, m["weights"])
    t = np.zeros((domain.kx, domain.ky), np.int64)
    for x, c in enumerate(per_x):
        if m["second"][x] >= 0:
            s = rng.binomial(c, m["second_share"])
            t[x, m["second"][x]] = s
            c -= s
        t[x, m["primary"][x]] += c
    return t


def _real_y(domain):
    return np.array([v != OTHER for v in domain.y_values])


def add_random_y(t, domain, rate, rng):
    """Typo-like errors: a share of correct records gets a uniformly random wrong (in-domain) y."""
    t = t.copy()
    moved = 0
    real = _real_y(domain)
    for x in range(domain.kx):
        targets = np.flatnonzero(domain.violating[x] & real)
        for y in np.flatnonzero(domain.allowed[x]):
            e = rng.binomial(t[x, y], rate)
            if e and len(targets):
                t[x, y] -= e
                t[x, targets] += rng.multinomial(e, np.full(len(targets), 1 / len(targets)))
                moved += e
    return t, moved


def add_out_of_domain(t, domain, rate, rng):
    """A share of correct records gets a value outside the y domain (encoded as OTHER)."""
    t = t.copy()
    other = domain.y_values.index(OTHER)
    moved = 0
    for x in range(domain.kx):
        for y in np.flatnonzero(domain.allowed[x]):
            e = rng.binomial(t[x, y], rate)
            t[x, y] -= e
            t[x, other] += e
            moved += e
    return t, moved


def add_systematic(t, domain, sizes, rng):
    """Repeated errors: for each size, one x sends that many of its users to one fixed wrong y."""
    t = t.copy()
    real = _real_y(domain)
    patterns = []
    order = rng.permutation(domain.kx)
    for size in sizes:
        size = int(round(size))
        for x in order:
            if any(p[0] == x for p in patterns) or t[x, domain.allowed[x]].sum() < 2 * size:
                continue
            y_wrong = int(rng.choice(np.flatnonzero(domain.violating[x] & real)))
            src = np.flatnonzero(domain.allowed[x])
            take = rng.multivariate_hypergeometric(t[x, src], size)
            t[x, src] -= take
            t[x, y_wrong] += size
            patterns.append((int(x), y_wrong, size))
            break
    return t, patterns


def add_x_default(t, domain, rate, rng, x0=None):
    """A buggy client writes a default x for a share of all records (keeping their y), like Tax's zip 01907."""
    t = t.copy()
    x0 = int(rng.integers(domain.kx)) if x0 is None else x0
    moved = 0
    for x in range(domain.kx):
        if x == x0:
            continue
        e = rng.binomial(t[x], rate)
        t[x] -= e
        t[x0] += e
        moved += int(e.sum())
    return t, x0, moved


def add_rule_drift(t, domain, rng, n_rows=2, share=0.3):
    """The data legitimately uses a second y for some x, but the reference table does not list it."""
    t = t.copy()
    real = _real_y(domain)
    single = [x for x in np.argsort(-t.sum(axis=1)) if domain.allowed[x].sum() == 1][3:]
    drift = []
    for x in single[:n_rows]:
        y_new = int(rng.choice(np.flatnonzero(domain.violating[x] & real)))
        y_old = int(np.flatnonzero(domain.allowed[x])[0])
        moved = rng.binomial(t[x, y_old], share)
        t[x, y_old] -= moved
        t[x, y_new] += moved
        drift.append((int(x), y_new, int(moved)))
    return t, drift


SCENARIOS = ("systematic", "random", "mixed", "x_default", "rule_drift")


def scenario(name, n, rate, seed, domain=None):
    """A synthetic population with a total error share of about `rate`, of one of the listed kinds."""
    rng = np.random.default_rng(seed)
    domain = domain or synthetic_domain()
    t = clean_table(n, domain, rng)
    info = {"scenario": name, "rate": rate}
    if name == "systematic":
        t, info["patterns"] = add_systematic(t, domain, np.array([0.5, 0.3, 0.2]) * rate * n, rng)
    elif name == "random":
        t, info["random"] = add_random_y(t, domain, rate, rng)
    elif name == "mixed":
        t, info["patterns"] = add_systematic(t, domain, np.array([0.5, 0.3, 0.2]) * 0.5 * rate * n, rng)
        t, info["random"] = add_random_y(t, domain, 0.35 * rate, rng)
        t, info["ood"] = add_out_of_domain(t, domain, 0.15 * rate, rng)
    elif name == "x_default":
        t, info["x0"], info["x_default"] = add_x_default(t, domain, 0.5 * rate, rng)
        t, info["random"] = add_random_y(t, domain, 0.5 * rate, rng)
    elif name == "rule_drift":
        t, info["drift"] = add_rule_drift(t, domain, rng)
        t, info["random"] = add_random_y(t, domain, rate, rng)
    else:
        raise ValueError(name)
    return t, domain, info


# =================================================================================================================
# Real data
# =================================================================================================================
def _read_csv(path):
    with open(path, newline="", encoding="utf-8", errors="replace") as fh:
        return list(csv.reader(fh))


def load_tax(raw_dir=None):
    """Tax (BART-generated errors, from the Raha benchmark): rule area_code -> state.

    The reference A(area_code) is the set of states paired with it in the clean file. The users hold the dirty file;
    a dirty state outside the clean state domain is encoded as OTHER. Ground truth: dirty vs clean, row by row.
    """
    raw_dir = raw_dir or os.path.join(RAW, "tax")
    clean, dirty = _read_csv(os.path.join(raw_dir, "clean.csv")), _read_csv(os.path.join(raw_dir, "dirty.csv"))
    h = clean[0]
    ia, ist = h.index("area_code"), h.index("state")
    pairs_c = [(r[ia], r[ist]) for r in clean[1:]]
    pairs_d = [(r[ia], r[ist]) for r in dirty[1:]]
    xs = sorted({a for a, _ in pairs_c})
    ys = sorted({s for _, s in pairs_c}) + [OTHER]
    xi, yi = {v: i for i, v in enumerate(xs)}, {v: j for j, v in enumerate(ys)}
    allowed = np.zeros((len(xs), len(ys)), bool)
    for a, s in pairs_c:
        allowed[xi[a], yi[s]] = True
    t = np.zeros(allowed.shape, np.int64)
    bad_x = 0
    for a, s in pairs_d:
        if a not in xi:
            bad_x += 1
            continue
        t[xi[a], yi.get(s, yi[OTHER])] += 1
    changed = sum(1 for c, d in zip(pairs_c, pairs_d) if c != d)
    info = {"dataset": "Tax", "rule": "area_code -> state", "rows": len(pairs_d), "rows_dropped_bad_x": bad_x,
            "rows_changed_in_pair": changed}
    return t, Domain(xs, ys, allowed, {"name": "Tax"}), info


BOROUGHS = ["BRONX", "BROOKLYN", "MANHATTAN", "QUEENS", "STATEN ISLAND"]


def _zip_borough_counts(path):
    """{zip: {borough: records}} from a Socrata aggregate, and the number of records without a valid zip."""
    per_zip, bad = {}, 0
    for r in json.load(open(path)):
        z, b, c = r.get("incident_zip"), r.get("borough") or "Unspecified", int(r["n"])
        if not z or not re.fullmatch(r"\d{5}", z):
            bad += c
            continue
        per_zip.setdefault(z, {}).setdefault(b, 0)
        per_zip[z][b] += c
    return per_zip, bad


def load_nyc311(path=None, reference_path=None):
    """NYC 311 service requests, 2024: rule zip -> borough, with the reference table built from 2023 records.

    A(zip) is the zip's majority borough among the 2023 requests, standing in for a one-borough-per-zip table
    compiled from historical records (no official one exists, since some zips cross borough lines). The users hold
    the 2024 records. Records without a valid zip, and zips with no 2023 majority among the five boroughs (non-NYC
    or new zips), are excluded. A record whose borough is 'Unspecified' is encoded as OTHER.
    """
    path = path or os.path.join(RAW, "nyc311", "zip_borough_2024.json")
    reference_path = reference_path or os.path.join(RAW, "nyc311", "zip_borough_2023.json")
    ref, _ = _zip_borough_counts(reference_path)
    majority = {z: max(d, key=d.get) for z, d in ref.items()}
    majority = {z: b for z, b in majority.items() if b in BOROUGHS}
    per_zip, excluded_missing = _zip_borough_counts(path)
    xs = sorted(z for z in per_zip if z in majority)
    excluded_no_reference = sum(sum(d.values()) for z, d in per_zip.items() if z not in majority)
    ys = BOROUGHS + [OTHER]
    yi = {v: j for j, v in enumerate(ys)}
    allowed = np.zeros((len(xs), len(ys)), bool)
    t = np.zeros(allowed.shape, np.int64)
    for i, z in enumerate(xs):
        allowed[i, yi[majority[z]]] = True
        for b, c in per_zip[z].items():
            t[i, yi.get(b, yi[OTHER])] += c
    changed = sum(1 for z in xs if max(per_zip[z], key=per_zip[z].get) != majority[z])
    info = {"dataset": "NYC 311 (2024)", "rule": "zip -> borough (majority in 2023)", "records": int(t.sum()),
            "excluded_missing_or_bad_zip": excluded_missing, "excluded_no_2023_reference": excluded_no_reference,
            "zips_whose_2024_majority_differs": changed}
    return t, Domain(xs, ys, allowed, {"name": "NYC311"}), info
