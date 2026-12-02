"""ldpmonitor: data-quality monitoring under local differential privacy.

Users hold records (x, y); a public reference table lists the allowed y values A(x) for every x. The collector only
receives eps-LDP reports and wants to (1) estimate how many records violate the table, (2) locate violation patterns,
and (3) estimate the count table as the users hold it.
"""
from . import audit, constraints, data, detect, estimate, mechanisms, pipeline, theory  # noqa: F401
