"""One simulated collection: our three-step monitor and every baseline on the same population.

Each design is a different protocol, so each gets its own simulated deployment over the same n users:

* ours      - a share `audit_fraction` of users send the audit bit (Step 1); the rest send (x, y) (Steps 2-3).
* B1/B2/B3  - all n users send (x, y) with the same oracle; post-processed by Norm-Sub, full-domain Base-Cut, or
              by zeroing every violating cell.
* B4        - on-device enforcement: every user maps a violating record to an allowed value and reports over the
              allowed cells only.
* B5        - PrivateClean-style encoding: x and y randomized separately with GRR (budget split), then the same
              constraint-aware cut with normal-approximation BH.
* oracle    - our Step-2 reports with the true pattern set (cells above rho * n) as support: a reference for Step 3,
              not an upper bound, since it drops real violating cells below the pattern threshold.
"""
from dataclasses import dataclass

import numpy as np

from . import audit, detect, estimate
from .constraints import true_patterns, true_row_patterns
from .mechanisms import AttributeGRR, make_oracle


@dataclass
class Config:
    eps: float
    audit_fraction: float = 0.1
    rho: float = 0.0005          # evaluation: a violation pattern holds more than rho * n users
    tau_share: float = 0.0       # test: H0 is "the candidate holds at most tau_share * m users" (0 = none)
    alpha: float = 0.05
    mech: str = "adaptive"
    baselines: bool = True


def run_once(table, domain, cfg, rng):
    table = np.asarray(table, dtype=np.int64)
    n = int(table.sum())
    truth = table / n
    tau_pop = cfg.rho * n
    pat_cells = true_patterns(table, domain, tau_pop)
    pat_rows = true_row_patterns(table, domain, tau_pop)
    null_cells = domain.violating & (table == 0)
    null_rows = domain.violating.any(axis=1) & (np.where(domain.violating, table, 0).sum(axis=1) == 0)
    viol_rate = float(truth[domain.violating].sum())
    out = {"n": n, "eps": cfg.eps, "true_rate": viol_rate, "n_true_cells": int(pat_cells.sum()),
           "n_true_rows": int(pat_rows.sum())}

    # ---------------- ours: split users between the audit and the (x, y) reports ----------------
    m_a = int(round(cfg.audit_fraction * n))
    aud_tab = rng.multivariate_hypergeometric(table.ravel(), m_a).reshape(table.shape) if m_a else 0 * table
    rep_tab = table - aud_tab
    m = n - m_a
    if m_a:
        yes = audit.simulate(int(aud_tab[domain.violating].sum()), m_a, cfg.eps, rng)
        p_hat, lo, hi = audit.estimate(yes, m_a, cfg.eps)
        out.update(audit_est=p_hat, audit_lo=lo, audit_hi=hi, audit_cover=lo <= viol_rate <= hi)

    oracle = make_oracle(cfg.mech, domain.k, cfg.eps)
    rep = oracle.simulate(rep_tab.ravel(), rng)
    f_hat = oracle.estimate(rep, m).reshape(table.shape)
    tau_m = cfg.tau_share * m
    det_c = detect.detect_cells(rep, m, oracle, domain, tau_m, cfg.alpha)
    det_r = detect.detect_rows(rep, m, oracle, domain, tau_m, cfg.alpha)
    out["oracle"] = oracle.name
    out["detected_cells"] = np.flatnonzero(det_c).tolist()
    out["detected_rows"] = np.flatnonzero(det_r).tolist()
    out.update({f"ours_cell_{k}": v for k, v in detect.score(det_c, pat_cells, null_cells).items()})
    out.update({f"ours_row_{k}": v for k, v in detect.score(det_r, pat_rows, null_rows).items()})
    out.update({f"ours_{k}": v for k, v in estimate.errors(
        estimate.constraint_aware(f_hat, domain.allowed, det_c), truth).items()})
    out.update({f"oracle_{k}": v for k, v in estimate.errors(
        estimate.constraint_aware(f_hat, domain.allowed, pat_cells), truth).items()})
    if not cfg.baselines:
        return out

    # ---------------- B1-B3: all n users send (x, y) ----------------
    oracle_n = make_oracle(cfg.mech, domain.k, cfg.eps)
    f_n = oracle_n.estimate(oracle_n.simulate(table.ravel(), rng), n).reshape(table.shape)
    out["noaudit_violating_est"] = audit.from_violating_cells(f_n, domain)
    out["noaudit_allowed_est"] = audit.from_allowed_cells(f_n, domain)
    out.update({f"B1_{k}": v for k, v in estimate.errors(estimate.norm_sub(f_n), truth).items()})
    b2, keep = estimate.base_cut(f_n, oracle_n.null_sigma(n), cfg.alpha)
    out.update({f"B2_{k}": v for k, v in estimate.errors(b2, truth).items()})
    out.update({f"B2_cell_{k}": v for k, v in detect.score(keep & domain.violating, pat_cells,
                                                            null_cells).items()})
    out.update({f"B3_{k}": v for k, v in estimate.errors(estimate.enforce_collector(f_n, domain.allowed),
                                                         truth).items()})

    # ---------------- B4: on-device enforcement over the allowed cells ----------------
    dev = np.where(domain.allowed, table, 0)
    canon = domain.canonical_y()
    dev[np.arange(domain.kx), canon] += np.where(domain.violating, table, 0).sum(axis=1)
    cells = dev[domain.allowed]
    o4 = make_oracle(cfg.mech, len(cells), cfg.eps)
    f4 = estimate.project_simplex(o4.estimate(o4.simulate(cells, rng), n))
    out.update({f"B4_{k}": v for k, v in estimate.errors(estimate.embed_allowed(f4, domain.allowed),
                                                         truth).items()})

    # ---------------- B5: PrivateClean-style attribute-wise GRR ----------------
    o5 = AttributeGRR(domain.kx, domain.ky, cfg.eps)
    r5 = o5.simulate(table, rng)
    f5, v5 = o5.estimate(r5, n), o5.var(r5, n)
    mask = domain.violating
    p5 = detect.normal_pvalues(f5[mask], np.sqrt(v5[mask]), cfg.tau_share)
    det5 = np.zeros(table.shape, bool)
    det5[mask] = detect.bh(p5, cfg.alpha)
    out.update({f"B5_{k}": v for k, v in estimate.errors(estimate.constraint_aware(f5, domain.allowed, det5),
                                                         truth).items()})
    out.update({f"B5_cell_{k}": v for k, v in detect.score(det5, pat_cells, null_cells).items()})
    return out
