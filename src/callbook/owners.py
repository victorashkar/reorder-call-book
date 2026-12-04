"""Synthetic account owners.

The source data has no sales reps, but a sales team's call book is split by
owner. Each account is given one of a fixed list of made-up names, chosen by a
hash of its customer ID, so the same customer gets the same owner on every
build, on every machine, whatever the as-of date or call order. The names are
invented and every sheet that shows them says so with OWNER_LABEL.

The hash is SHA-256 of "owner:" + customer ID. The committed extract picks its
customers with MD5(customer ID) % 40 == 0; reusing that MD5 here would give
every extract customer the same owner (any value divisible by 40 is also
divisible by 5), so the owner hash is deliberately a different one.
"""

from __future__ import annotations

import hashlib

OWNER_LABEL = "Owner (synthetic, not in the source data)"

# Made-up names. They are not people in the source data or anywhere else.
OWNERS = (
    "Ana Brightwater",
    "Bram Oakley",
    "Cleo Marsh",
    "Dev Hollins",
    "Esme Varga",
)

ALL_OWNERS = "All"


def owner_for(customer_id: int | str) -> str:
    """Return the synthetic owner of an account; stable for a given customer ID."""
    digest = hashlib.sha256(f"owner:{int(customer_id)}".encode("ascii")).hexdigest()
    return OWNERS[int(digest[:8], 16) % len(OWNERS)]
