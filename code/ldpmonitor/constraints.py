"""Domains and unary reference constraints.

A record is a pair (x, y). A unary constraint gives, for every x, the set A(x) of y values that a public reference
table allows (a constant CFD / master-data rule). A pair with y not in A(x) is a *violation*. Unary constraints are
the only integrity constraints a device can check on its own record, which is what makes the audit bit possible.

Tables are numpy arrays of shape (kx, ky) holding counts of users per cell.
"""
from dataclasses import dataclass, field

import numpy as np

OTHER = "OTHER"


@dataclass
class Domain:
    x_values: list
    y_values: list
    allowed: np.ndarray  # bool (kx, ky): the reference table known to the collector
    meta: dict = field(default_factory=dict)

    def __post_init__(self):
        self.allowed = np.asarray(self.allowed, dtype=bool)
        assert self.allowed.shape == (len(self.x_values), len(self.y_values))
        assert self.allowed.any(axis=1).all(), "every x needs at least one allowed y"

    @property
    def kx(self):
        return len(self.x_values)

    @property
    def ky(self):
        return len(self.y_values)

    @property
    def k(self):
        return self.kx * self.ky

    @property
    def violating(self):
        return ~self.allowed

    @property
    def n_violating_cells(self):
        return int(self.violating.sum())

    def canonical_y(self):
        """Index of one allowed y per x (the first allowed value), used by on-device enforcement."""
        return self.allowed.argmax(axis=1)

    def cell_name(self, i, j):
        return f"({self.x_values[i]}, {self.y_values[j]})"


def violation_mass(table, domain):
    """Number of users whose record violates the reference table."""
    return int(np.asarray(table)[domain.violating].sum())


def row_violation_mass(table, domain):
    """Per-x number of violating users."""
    t = np.asarray(table)
    return np.where(domain.violating, t, 0).sum(axis=1)


def true_patterns(table, domain, tau_count):
    """Violating cells holding more than tau_count users: the targets of cell-level detection."""
    return domain.violating & (np.asarray(table) > tau_count)


def true_row_patterns(table, domain, tau_count):
    """x values whose violating mass exceeds tau_count: the targets of row-level detection."""
    return row_violation_mass(table, domain) > tau_count
