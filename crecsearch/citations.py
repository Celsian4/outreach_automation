"""Citations, built only from a unit's stored metadata and the passage's page markers."""
from __future__ import annotations

from crecsearch.model import Unit

# Bluebook month abbreviations (T12)
MONTHS = ("Jan.", "Feb.", "Mar.", "Apr.", "May", "June", "July", "Aug.", "Sept.", "Oct.", "Nov.",
          "Dec.")


def cite(unit: Unit, page_start: str, page_end: str) -> str:
    """Bound: `151 Cong. Rec. 1234-1236 (2005)`. Daily: `171 Cong. Rec. S7609-S7610 (daily ed.
    Sept. 3, 2025)`. The bound year is the volume's (`unit.year`). Daily pages carry their H/S/E/D prefix already; the end page is shown only
    when it differs from the start."""
    if not page_start or not page_end:
        raise ValueError(f"no page for a citation in {unit.unit_id}")
    pages = page_start if page_end == page_start else f"{page_start}-{page_end}"
    if unit.edition == "daily":
        d = unit.date
        return f"{unit.volume} Cong. Rec. {pages} (daily ed. {MONTHS[d.month - 1]} {d.day}, {d.year})"
    return f"{unit.volume} Cong. Rec. {pages} ({unit.year})"
